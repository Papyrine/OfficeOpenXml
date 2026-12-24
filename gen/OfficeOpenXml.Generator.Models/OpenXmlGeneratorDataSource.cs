// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Collections.Immutable;
using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeOpenXml.Generator.Models;
using OfficeOpenXml.Generator.Schematron;

namespace OfficeOpenXml.Generator;

public record OpenXmlGeneratorDataSource
{
    static readonly JsonSerializerOptions _options = new()
    {
        Converters =
        {
            new JsonStringEnumConverter(),
            new QualifiedNameConverter(),
            new TypedQNameConverter(),
        },
    };

    /// <remarks>
    /// The data files are kept the same as upstream's, so they use its namespaces.
    /// </remarks>
    public static T? Deserialize<T>(string? content) => content is null
        ? default
        : JsonSerializer.Deserialize<T>(content.Replace("DocumentFormat.OpenXml", "OfficeOpenXml"), _options);

    public ImmutableArray<NamespaceInfo> KnownNamespaces { get; init; } = ImmutableArray.Create<NamespaceInfo>();

    public ImmutableArray<SchemaNamespace> Namespaces { get; init; } = ImmutableArray.Create<SchemaNamespace>();

    public ImmutableArray<Part> Parts { get; init; } = ImmutableArray.Create<Part>();

    public ImmutableArray<SchematronEntry> Schematrons { get; init; } = ImmutableArray.Create<SchematronEntry>();

    public ImmutableArray<StronglyTypedNamespace> TypedNamespaces { get; init; } = ImmutableArray.Create<StronglyTypedNamespace>();

    public ImmutableArray<StronglyTypedElement> TypedClasses { get; init; } = ImmutableArray.Create<StronglyTypedElement>();

    public ImmutableArray<Part> Packages { get; init; } = ImmutableArray.Create<Part>();
}
