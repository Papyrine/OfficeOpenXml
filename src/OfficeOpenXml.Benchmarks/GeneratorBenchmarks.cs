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
    const string Code =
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

    static readonly CSharpParseOptions _parseOptions = new(LanguageVersion.Preview);

    CSharpCompilation _compilation;
    CSharpCompilation _changedCompilation;
    GeneratorDriver _driver;
    DataFile _dataFile;
    DataFile _changedDataFile;

    [GlobalSetup(Target = nameof(FirstRun))]
    public void SetupCompilation() =>
        _compilation = CSharpCompilation.Create(
            "Sample",
            [Parse(Code)],
            [MetadataReference.CreateFromFile(typeof(object).Assembly.Location)],
            new(OutputKind.DynamicallyLinkedLibrary));

    [GlobalSetup(Targets = [nameof(CodeChange), nameof(DataChange)])]
    public void SetupDriver()
    {
        SetupCompilation();
        _driver = FirstRun();
        _changedCompilation = _compilation.AddSyntaxTrees(Parse("class Unrelated;"));
        _dataFile = GeneratorData.Files.First(_ => _.Type == "Schema");
        _changedDataFile = new(_dataFile.Path, SourceText.From($"{_dataFile.GetText()}\n"));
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
                _parseOptions,
                new OptionsProvider())
            .RunGenerators(_compilation);

    /// <summary>
    /// What an edit to the code costs in an IDE, where nothing has to be generated again.
    /// </summary>
    [Benchmark]
    public GeneratorDriver CodeChange() =>
        _driver.RunGenerators(_changedCompilation);

    /// <summary>
    /// What an edit to one schema file costs in an IDE, where everything is generated again.
    /// </summary>
    [Benchmark]
    public GeneratorDriver DataChange() =>
        _driver
            .ReplaceAdditionalText(_dataFile, _changedDataFile)
            .RunGenerators(_compilation);

    static SyntaxTree Parse(string code) =>
        CSharpSyntaxTree.ParseText(code, _parseOptions);

    sealed class OptionsProvider : AnalyzerConfigOptionsProvider
    {
        static readonly Options _none = new([]);

        public override AnalyzerConfigOptions GlobalOptions { get; } =
            new Options(
                new()
                {
                    ["build_property.OfficeOpenXml_Generator_NamespaceLookup"] = "true",
                    ["build_property.OfficeOpenXml_Generator_Parts"] = "true",
                    ["build_property.OfficeOpenXml_Generator_Schemas"] = "true",
                    ["build_property.OfficeOpenXml_Generator_Linq"] = "true",
                });

        public override AnalyzerConfigOptions GetOptions(SyntaxTree tree) => _none;

        public override AnalyzerConfigOptions GetOptions(AdditionalText textFile) =>
            new Options(
                new()
                {
                    ["build_metadata.AdditionalFiles.OpenXml"] = ((DataFile)textFile).Type
                });
    }

    sealed class Options(Dictionary<string, string> values) : AnalyzerConfigOptions
    {
        public override bool TryGetValue(string key, out string value) =>
            values.TryGetValue(key, out value);
    }
}
