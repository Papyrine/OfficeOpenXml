using OfficeOpenXml.Packaging;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests;

public class MarkupCompatibilityAttributeTests
{
    const string Namespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    static readonly string[] _names = ["Ignorable", "ProcessContent", "PreserveElements", "PreserveAttributes", "MustUnderstand"];

    [Test]
    public async Task SetGetAndRemove()
    {
        var paragraph = new Paragraph();
        Assert.ThrowsExactly<KeyNotFoundException>(() => paragraph.GetAttribute("Ignorable", Namespace));

        foreach (var name in _names)
        {
            paragraph.SetAttribute(new OpenXmlAttribute("mc", name, Namespace, $"{name}1"));
        }

        var attributes = paragraph.MCAttributes;
        await Assert.That(new[] { attributes.Ignorable, attributes.ProcessContent, attributes.PreserveElements, attributes.PreserveAttributes, attributes.MustUnderstand }.Select(_ => _.Value))
            .IsEquivalentTo(_names.Select(_ => $"{_}1"));

        var other = new MarkupCompatibilityAttributes
        {
            Ignorable = "Ignorable1",
            ProcessContent = "ProcessContent1",
            PreserveElements = "PreserveElements1",
            PreserveAttributes = "PreserveAttributes1",
            MustUnderstand = "MustUnderstand1",
        };
        await Assert.That(attributes.Equals(other)).IsTrue();
        await Assert.That(attributes.GetHashCode()).IsEqualTo(other.GetHashCode());

        foreach (var name in _names)
        {
            var attribute = paragraph.GetAttribute(name, Namespace);
            await Assert.That(attribute.Value).IsEqualTo($"{name}1");
            await Assert.That(paragraph.GetAttributes()).Contains(attribute);

            paragraph.RemoveAttribute(name, Namespace);
            await Assert.That(paragraph.GetAttributes()).DoesNotContain(attribute);
        }

        await Assert.That(paragraph.GetAttributes()).IsEmpty();
        await Assert.That(attributes.Equals(other)).IsFalse();
        Assert.ThrowsExactly<KeyNotFoundException>(() => paragraph.GetAttribute("Unknown", Namespace));
    }

    /// <summary>
    /// Files say which namespaces have to be understood, both on normal elements and within alternate content.
    /// </summary>
    [Test]
    [Arguments("w14", FileFormatVersions.Office2010, null)]
    [Arguments("w14", FileFormatVersions.Office2007, typeof(NamespaceNotUnderstandException))]
    [Arguments("w14 new", FileFormatVersions.Office2010, typeof(NamespaceNotUnderstandException))]
    [Arguments("missing", FileFormatVersions.Office2010, typeof(InvalidMCContentException))]
    public async Task MustUnderstand(string prefixes, FileFormatVersions version, Type expected)
    {
        var paragraph = $"<w:p mc:MustUnderstand=\"{prefixes}\"/>";

        await Assert.That(Load(paragraph, version)?.GetType()).IsEqualTo(expected);
        await Assert.That(Load($"<mc:AlternateContent><mc:Choice Requires=\"new\"/><mc:Fallback>{paragraph}</mc:Fallback></mc:AlternateContent>", version)?.GetType())
            .IsEqualTo(expected);

        // Not checked unless asked for
        await Assert.That(Load(paragraph, null)).IsNull();
    }

    static Exception Load(string body, FileFormatVersions? version)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        using (var writer = new StreamWriter(document.AddMainDocumentPart().GetStream(FileMode.Create)))
        {
            writer.Write(
                $"""
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="{Namespace}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:new="urn:new">
                  <w:body>{body}</w:body>
                </w:document>
                """);
        }

        var settings = new OpenSettings();
        if (version is not null)
        {
            settings.MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessAllParts, version.Value);
        }

        using (var document = WordprocessingDocument.Open(stream, false, settings))
        {
            try
            {
                // Reads every element
                _ = document.MainDocumentPart.Document.Descendants().Count();
                return null;
            }
            catch (Exception exception)
            {
                return exception;
            }
        }
    }
}
