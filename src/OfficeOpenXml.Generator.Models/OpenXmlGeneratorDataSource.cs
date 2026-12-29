// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Generator.Models;
using OfficeOpenXml.Generator.Schematron;

namespace OfficeOpenXml.Generator;

public record OpenXmlGeneratorDataSource
{
    static readonly JsonSerializerOptions options = new()
    {
        Converters =
        {
            new JsonStringEnumConverter(),
            new QualifiedNameConverter(),
            new TypedQNameConverter(),
        },
    };

    /// <summary>
    /// Reads the JSON of a data file. This changes <paramref name="json"/>.
    /// </summary>
    /// <param name="json">The content of the file.</param>
    /// <param name="path">
    /// The path of the file. With it, the exception for a file that isn't valid JSON, or not the JSON of
    /// <typeparamref name="T"/>, says which file that is.
    /// </param>
    public static T? Deserialize<T>(Span<char> json, string? path = null)
    {
        T? result;

        try
        {
            result = JsonSerializer.Deserialize<T>(RenameNamespaces(json), options);
        }
        catch (JsonException exception) when (path is not null)
        {
            // A build only shows the type and the message of an exception from a generator (CS8785),
            // and the message of this one has the line but not the file
            throw new InvalidDataException($"The data file '{path}' can't be read: {exception.Message}", exception);
        }

        // Before anything reads the types, because SchemaType keeps what it works out from them
        if (result is SchemaNamespace schema)
        {
            SchemaCorrections.Apply(schema);
        }
        else if (result is StronglyTypedElement[] classes)
        {
            result = (T) (object) SchemaCorrections.Apply(classes);
        }
        else if (result is Part part)
        {
            PartCorrections.Apply(part);
        }

        return result;
    }

    /// <remarks>
    /// The data files are kept the same as upstream's, so they use its namespaces.
    /// The new name is shorter, so this can move the text that follows it, instead of copying the whole file.
    /// </remarks>
    static Span<char> RenameNamespaces(Span<char> json)
    {
        var oldName = "DocumentFormat.OpenXml".AsSpan();
        var newName = "OfficeOpenXml".AsSpan();

        var remaining = json;
        var length = 0;

        while (remaining.IndexOf(oldName) is var index and >= 0)
        {
            remaining[..index].CopyTo(json[length..]);
            length += index;

            newName.CopyTo(json[length..]);
            length += newName.Length;

            remaining = remaining[(index + oldName.Length)..];
        }

        remaining.CopyTo(json[length..]);

        return json[..(length + remaining.Length)];
    }

    public ImmutableArray<NamespaceInfo> KnownNamespaces { get; init; } = [];

    public ImmutableArray<SchemaNamespace> Namespaces { get; init; } = [];

    public ImmutableArray<Part> Parts { get; init; } = [];

    public ImmutableArray<SchematronEntry> Schematrons { get; init; } = [];

    public ImmutableArray<StronglyTypedNamespace> TypedNamespaces { get; init; } = [];

    public ImmutableArray<StronglyTypedElement> TypedClasses { get; init; } = [];

    public ImmutableArray<Part> Packages { get; init; } = [];
}
