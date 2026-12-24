using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.Diagnostics;
using Microsoft.CodeAnalysis.Text;
using OfficeOpenXml.Generator;

/// <summary>
/// Runs the generator the way a build does: SourceGenerator.targets tags each data file with an OpenXml type, and passes the switches as MSBuild properties.
/// </summary>
static class GeneratorRunner
{
    public const string AttributeFile = "Attributes.g.cs";

    public static readonly string[] AllSwitches = ["NamespaceLookup", "Parts", "Schemas", "Linq"];

    public static GeneratorDriver Run(IEnumerable<DataFile> files, string[] switches, string source = "") =>
        CreateDriver(files, switches.ToDictionary(_ => _, _ => "true"))
            .RunGenerators(CreateCompilation(source));

    public static GeneratorDriver CreateDriver(IEnumerable<DataFile> files, IReadOnlyDictionary<string, string> switches) =>
        CSharpGeneratorDriver.Create(
            [new OpenXmlGenerator().AsSourceGenerator()],
            files,
            optionsProvider: new OptionsProvider(switches),
            driverOptions: new(IncrementalGeneratorOutputKind.None, trackIncrementalGeneratorSteps: true));

    public static CSharpCompilation CreateCompilation(string source) =>
        CSharpCompilation.Create(
            "Sample",
            [CSharpSyntaxTree.ParseText(source)],
            [MetadataReference.CreateFromFile(typeof(object).Assembly.Location)],
            new(OutputKind.DynamicallyLinkedLibrary));

    public static GeneratorRunResult GetResult(this GeneratorDriver driver) =>
        driver.GetRunResult().Results.Single();

    /// <summary>
    /// The names of the generated files, without the attribute that is always generated.
    /// </summary>
    public static IEnumerable<string> GetFileNames(this GeneratorDriver driver) =>
        driver.GetResult().GeneratedSources
            .Select(_ => _.HintName)
            .Where(_ => _ != AttributeFile);

    public static string GetFile(this GeneratorDriver driver, string name) =>
        driver.GetResult().GeneratedSources
            .Single(_ => _.HintName == name)
            .SourceText
            .ToString();

    sealed class OptionsProvider(IReadOnlyDictionary<string, string> switches) : AnalyzerConfigOptionsProvider
    {
        static readonly Options _none = new([]);

        public override AnalyzerConfigOptions GlobalOptions { get; } =
            new Options(switches.ToDictionary(_ => $"build_property.OfficeOpenXml_Generator_{_.Key}", _ => _.Value));

        public override AnalyzerConfigOptions GetOptions(SyntaxTree tree) => _none;

        public override AnalyzerConfigOptions GetOptions(AdditionalText textFile) =>
            textFile is DataFile { Type: { } type }
                ? new Options(
                    new()
                    {
                        ["build_metadata.AdditionalFiles.OpenXml"] = type
                    })
                : _none;
    }

    sealed class Options(Dictionary<string, string> values) : AnalyzerConfigOptions
    {
        public override bool TryGetValue(string key, out string value) =>
            values.TryGetValue(key, out value!);
    }
}

/// <param name="Type">The OpenXml metadata of the file, or null when it has none.</param>
/// <param name="Json">The content of the file.</param>
sealed class DataFile(string? type, string json) : AdditionalText
{
    public string? Type { get; } = type;

    public override string Path => $"{Type}.json";

    public override SourceText GetText(CancellationToken cancellationToken = default) => SourceText.From(json);
}
