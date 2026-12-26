// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO.Packaging;
using System.Xml.Linq;
using OfficeOpenXml.Features;

namespace OfficeOpenXml.Packaging;

/// <summary>
/// Extensions to convert to and from FlatOpc
/// </summary>
public static class FlatOpcExtensions
{
    const string relationshipContentType = "application/vnd.openxmlformats-package.relationships+xml";

    const string altChunkRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk";

    static readonly XNamespace pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";

    /// <summary>
    /// Converts an OpenXml package in OPC format to string in Flat OPC format.
    /// </summary>
    /// <returns>The OpenXml package in Flat OPC format.</returns>
    public static string ToFlatOpcString(this OpenXmlPackage package)
        => package.ToFlatOpcDocument().ToString();

    /// <summary>
    /// Converts an OpenXml package in OPC format to an <see cref="XDocument"/>
    /// in Flat OPC format.
    /// </summary>
    public static XDocument ToFlatOpcDocument(this OpenXmlPackage openXmlPackage)
    {
        ArgumentNullException.ThrowIfNull(openXmlPackage);

        XProcessingInstruction? instruction = default;

        if (openXmlPackage.Features.Get<IProgrammaticIdentifierFeature>() is { ProgramId: { } progId })
        {
            instruction = new("mso-application", $"""
                                                  progid="{progId}"
                                                  """);
        }

        // Save the contents of all parts and relationships that are contained
        // in the OpenXml package to make sure we convert a consistent state.
        // This will also invoke ThrowIfObjectDisposed(), so we don't need
        // to call it here.
        openXmlPackage.Save();

        var package = openXmlPackage.Features.GetRequired<IPackageFeature>().Package;

        // Identify all AlternativeFormatInputParts (AltChunk parts).
        // This is necessary because AltChunk parts must be treated as binary
        // parts regardless of the actual content type, which might even be
        // XML-related such as application/xhtml+xml.
        var altChunkPartUris = new HashSet<Uri>(
            package.GetParts()
                .Where(part => part.ContentType != relationshipContentType)
                .SelectMany(part => part.Relationships.Where(r => string.Equals(r.RelationshipType, altChunkRelationshipType, StringComparison.Ordinal)))
                .Select(pr => PackUriHelper.ResolvePartUri(pr.SourceUri, pr.TargetUri)));

        // Create an XML document with a standalone declaration, processing
        // instruction (if not null), and a package root element with a
        // namespace declaration and one child element for each part.
        return new(
            new("1.0", "UTF-8", "yes"),
            instruction!,
            new XElement(
                pkg + "package",
                new XAttribute(XNamespace.Xmlns + "pkg", pkg.ToString()),
                package.GetParts().Select(part => GetContentsAsXml(part, altChunkPartUris))));
    }

    /// <summary>
    /// Gets the <see cref="PackagePart"/>'s XML or binary contents as an <see cref="XElement"/>.
    /// </summary>
    /// <param name="part">The package part.</param>
    /// <param name="altChunkPartUris">The collection of AlternativeFormatInputPart URIs.</param>
    /// <returns>The corresponding <see cref="XElement"/>.</returns>
    static XElement GetContentsAsXml(IPackagePart part, HashSet<Uri> altChunkPartUris)
    {
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Ignore,
        };

        if (part.ContentType.EndsWith("xml", StringComparison.Ordinal) &&
            !altChunkPartUris.Contains(part.Uri))
        {
            using var stream = part.GetStream();
            using var streamReader = new StreamReader(stream);
            using var xmlReader = XmlReader.Create(streamReader, settings);

            // Some content, such as SVG, may have a preamble and doctype. Office does not include this, so we
            // load the content as a document and then just extract the root node.
            var doc = XDocument.Load(xmlReader);

            return new(
                pkg + "part",
                new XAttribute(pkg + "name", part.Uri),
                new XAttribute(pkg + "contentType", part.ContentType),
                new XElement(pkg + "xmlData", doc.Root));
        }

        return GetBinaryPartContentsAsXml(part);
    }

    static XElement GetBinaryPartContentsAsXml(IPackagePart part) => new(
            pkg + "part",
            new XAttribute(pkg + "name", part.Uri),
            new XAttribute(pkg + "contentType", part.ContentType),
            new XAttribute(pkg + "compression", "store"),
            new XElement(pkg + "binaryData", ToChunkedBase64String(part)));

    static string ToChunkedBase64String(IPackagePart part)
    {
        using var stream = part.GetStream();
        var size = checked((int)stream.Length);
        var buffer = new byte[size];
        stream.ReadExactly(buffer, 0, size);

        return ToChunkedBase64String(buffer);
    }

    static string ToChunkedBase64String(byte[] byteArray)
        => Convert.ToBase64String(byteArray, Base64FormattingOptions.InsertLineBreaks);

    internal static IPackageFactory<TPackage> WithFlatOpcTemplate<TPackage>(this IPackageFactory<TPackage> builder, string text, bool? isEditable = default)
        where TPackage : OpenXmlPackage
        => builder.WithFlatOpcTemplate(XDocument.Parse(text), isEditable);

    internal static IPackageFactory<TPackage> WithFlatOpcTemplate<TPackage>(this IPackageFactory<TPackage> builder, XDocument document, bool? isEditable = default)
        where TPackage : OpenXmlPackage
    {
        builder.Template += package =>
        {
            var p = package.Features.GetRequired<IPackageFeature>().Package;

            if (p.GetParts().Any())
            {
                throw new InvalidOperationException("FlatOpc must be loaded into an empty package");
            }

            if (document.Root is not null)
            {
                AddPackageParts(document.Root, p);
            }

#if NETFRAMEWORK
            if (package.CanSave)
            {
                package.Save();
            }
#endif

            if (isEditable.HasValue)
            {
                package.Reload(isEditable);
            }
        };

        return builder;
    }

    static void AddPackageParts(XElement flatOpcPackage, IPackage package)
    {
        foreach (var flatOpcPart in flatOpcPackage.Elements())
        {
            if (flatOpcPart.Elements(pkg + "xmlData").Any())
            {
                AddXmlPackagePart(flatOpcPart, package);
            }
            else if (flatOpcPart.Elements(pkg + "binaryData").Any())
            {
                AddBinaryPackagePart(flatOpcPart, package);
            }
            else
            {
                // We expect the Flat OPC part to have either a pkg:xmlData
                // or a pkg:binaryData child element.
                throw new ArgumentOutOfRangeException(nameof(flatOpcPackage));
            }
        }
    }

    static void AddXmlPackagePart(XElement flatOpcPart, IPackage package)
    {
        var part = CreatePackagePart(flatOpcPart, package);

        using var stream = part.GetStream(FileMode.Create);
        using var xmlWriter = new XmlDOMTextWriter(stream);

        var rootElement = flatOpcPart.Elements(pkg + "xmlData").Elements().First();
        rootElement.WriteTo(xmlWriter);
    }

    static void AddBinaryPackagePart(XElement flatOpcPart, IPackage package)
    {
        var part = CreatePackagePart(flatOpcPart, package);

        using var stream = part.GetStream(FileMode.Create);
        using var binaryWriter = new BinaryWriter(stream);

        var chunkedBase64String = flatOpcPart.Element(pkg + "binaryData")?.Value;
        var byteArray = FromChunkedBase64String(chunkedBase64String);
        binaryWriter.Write(byteArray);
    }

    static IPackagePart CreatePackagePart(XElement flatOpcPart, IPackage package)
    {
        var name = flatOpcPart.Attribute(pkg + "name")?.Value;
        var contentType = flatOpcPart.Attribute(pkg + "contentType")?.Value;

        if (name is null || contentType is null)
        {
            throw new InvalidDataException();
        }

        var uri = new Uri(name, UriKind.Relative);
        return package.CreatePart(uri, contentType, CompressionOption.SuperFast);
    }

    static byte[] FromChunkedBase64String(string? chunkedBase64String)
    {
        if (chunkedBase64String is null)
        {
            return [];
        }

        return Convert.FromBase64String(chunkedBase64String);
    }
}
