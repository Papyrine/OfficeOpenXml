using System.Collections.Immutable;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.Text;
using OfficeOpenXml.Generator;
using OfficeOpenXml.Generator.Models;
using OfficeOpenXml.Generator.Schematron;

/// <summary>
/// The files in data/. The project embeds them, with the type that SourceGenerator.targets gives each file as its folder.
/// </summary>
static class GeneratorData
{
    public static ImmutableArray<DataFile> Files { get; } =
    [
        .. typeof(GeneratorData).Assembly
            .GetManifestResourceNames()
            .Select(DataFile.Load)
    ];

    /// <summary>
    /// Reads the files the way GeneratorExtensions.GetOpenXmlGeneratorContext does.
    /// </summary>
    public static OpenXmlGeneratorDataSource Read()
    {
        var parts = Read<Part>("Part").ToLookup(_ => _.IsPackage);

        return new()
        {
            KnownNamespaces = [.. Read<NamespaceInfo[]>("Namespace").SelectMany(_ => _)],
            Namespaces = [.. Read<SchemaNamespace>("Schema")],
            Parts = [.. parts[false]],
            Packages = [.. parts[true]],
            Schematrons = [.. Read<SchematronEntry[]>("Schematron").SelectMany(_ => _)],
            TypedClasses = [.. Read<StronglyTypedElement[]>("TypedSchema").SelectMany(_ => _)],
            TypedNamespaces = [.. Read<StronglyTypedNamespace[]>("TypedNamespace").SelectMany(_ => _)],
        };
    }

    static IEnumerable<T> Read<T>(string type) =>
        Files
            .Where(_ => _.Type == type)
            .Select(_ => _.GetText().Deserialize<T>()!);
}

sealed class DataFile(string path, SourceText text) : AdditionalText
{
    public string Type { get; } = path[..path.IndexOf('/')];

    public override string Path => path;

    public override SourceText GetText(CancellationToken cancellationToken = default) => text;

    /// <remarks>
    /// The text comes from a stream, as it does in the compiler, because Roslyn then stores long files in pieces that the generator has to join.
    /// </remarks>
    public static DataFile Load(string name)
    {
        using var stream = typeof(DataFile).Assembly.GetManifestResourceStream(name)!;
        return new(name, SourceText.From(stream));
    }
}
