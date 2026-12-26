using System.Diagnostics.CodeAnalysis;
using BenchmarkDotNet.Attributes;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.Diagnostics;
using Microsoft.CodeAnalysis.Text;
using OfficeOpenXml.Generator;

namespace OfficeOpenXml.Benchmarks;

/// <summary>
/// The whole source generator on the real data, run by the compiler.
/// </summary>
/// <remarks>
/// The compiler parses the generated code later, when it first needs it, so that isn't included.
/// </remarks>
public class GeneratorBenchmarks
{
    const string code =
        """
        namespace OfficeOpenXml.Packaging;

        partial class PresentationDocument
        {
            [OpenXmlPackage("PresentationDocument")]
            partial class PresentationDocumentFeatures;
        }

        partial class SpreadsheetDocument
        {
            [OpenXmlPackage("SpreadsheetDocument")]
            partial class SpreadsheetDocumentFeatures;
        }

        partial class WordprocessingDocument
        {
            [OpenXmlPackage("WordprocessingDocument")]
            partial class WordprocessingDocumentFeatures;
        }
        """;

    static readonly CSharpParseOptions parseOptions = new(LanguageVersion.Preview);

    CSharpCompilation compilation = null!;
    CSharpCompilation changedCompilation = null!;
    GeneratorDriver driver = null!;
    DataFile dataFile = null!;
    DataFile changedDataFile = null!;

    [GlobalSetup(Target = nameof(FirstRun))]
    public void SetupCompilation() =>
        compilation = CSharpCompilation.Create(
            "Sample",
            [Parse(code)],
            [MetadataReference.CreateFromFile(typeof(object).Assembly.Location)],
            new(OutputKind.DynamicallyLinkedLibrary));

    [GlobalSetup(Targets = [nameof(CodeChange), nameof(DataChange)])]
    public void SetupDriver()
    {
        SetupCompilation();
        driver = FirstRun();
        changedCompilation = compilation.AddSyntaxTrees(Parse("class Unrelated;"));
        dataFile = GeneratorData.Files.First(_ => _.Type == "Schema");
        changedDataFile = new(dataFile.Path, SourceText.From($"{dataFile.GetText()}\n"));
    }

    /// <summary>
    /// What each target framework costs in a build.
    /// </summary>
    [Benchmark]
    public GeneratorDriver FirstRun() =>
        CSharpGeneratorDriver
            .Create(
                [new OpenXmlGenerator().AsSourceGenerator()],
                GeneratorData.Files,
                parseOptions,
                new OptionsProvider())
            .RunGenerators(compilation);

    /// <summary>
    /// What an edit to the code costs in an IDE, where nothing has to be generated again.
    /// </summary>
    [Benchmark]
    public GeneratorDriver CodeChange() =>
        driver.RunGenerators(changedCompilation);

    /// <summary>
    /// What an edit to one schema file costs in an IDE, where everything is generated again.
    /// </summary>
    [Benchmark]
    public GeneratorDriver DataChange() =>
        driver
            .ReplaceAdditionalText(dataFile, changedDataFile)
            .RunGenerators(compilation);

    static SyntaxTree Parse(string code) =>
        CSharpSyntaxTree.ParseText(code, parseOptions);

    sealed class OptionsProvider : AnalyzerConfigOptionsProvider
    {
        static readonly Options none = new([]);

        public override AnalyzerConfigOptions GlobalOptions { get; } =
            new Options(
                new()
                {
                    ["build_property.OfficeOpenXml_Generator_NamespaceLookup"] = "true",
                    ["build_property.OfficeOpenXml_Generator_Parts"] = "true",
                    ["build_property.OfficeOpenXml_Generator_Schemas"] = "true",
                    ["build_property.OfficeOpenXml_Generator_Linq"] = "true",
                });

        public override AnalyzerConfigOptions GetOptions(SyntaxTree tree) => none;

        public override AnalyzerConfigOptions GetOptions(AdditionalText textFile) =>
            new Options(
                new()
                {
                    ["build_metadata.AdditionalFiles.OpenXml"] = ((DataFile)textFile).Type
                });
    }

    sealed class Options(Dictionary<string, string> values) : AnalyzerConfigOptions
    {
        public override bool TryGetValue(string key, [NotNullWhen(true)] out string? value) =>
            values.TryGetValue(key, out value);
    }
}
