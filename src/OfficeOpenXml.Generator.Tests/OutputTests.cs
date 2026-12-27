using System.Globalization;
using Microsoft.CodeAnalysis;

namespace OfficeOpenXml.Generator.Tests;

/// <summary>
/// What each kind of output looks like, and what turns it on.
/// </summary>
public class OutputTests
{
    [Test]
    public async Task Namespaces() => await VerifyOutput("NamespaceLookup");

    [Test]
    public async Task Parts() => await VerifyOutput("Parts");

    [Test]
    public async Task Schemas() => await VerifyOutput("Schemas");

    [Test]
    public async Task Linq() => await VerifyOutput("Linq");

    static SettingsTask VerifyOutput(string name) =>
        Verify(GeneratorRunner.Run(SampleData.All, [name]))
            .IgnoreGeneratedResult(_ => _.HintName == GeneratorRunner.AttributeFile);

    /// <summary>
    /// The files in the data folder come from upstream, so they use its namespaces.
    /// </summary>
    [Test]
    public async Task UpstreamNamespacesAreRenamed()
    {
        var upstream = Generate("DocumentFormat.OpenXml.Main");

        var schema = upstream["sample_org_main.g.cs"];
        await Assert.That(schema).Contains("namespace OfficeOpenXml.Main");

        // The enum is in the namespace of the class, so it is written without it. That needs the same name for both.
        await Assert.That(schema).Contains("EnumValue<AlignValues>");
        await Assert.That(schema).DoesNotContain("DocumentFormat");
        await Assert.That(upstream).IsEquivalentTo(Generate("OfficeOpenXml.Main"));

        static Dictionary<string, string> Generate(string name)
        {
            var files = SampleData.All
                .Select(_ => new DataFile(_.Type, _.GetText().ToString().Replace("Sample.Main", name)));

            return GeneratorRunner.Run(files, GeneratorRunner.AllSwitches)
                .GetResult().GeneratedSources
                .ToDictionary(_ => _.HintName, _ => _.SourceText.ToString());
        }
    }

    /// <summary>
    /// CI builds src/generated again and fails when it differs, so the output can't depend on the computer.
    /// In Danish, "aa" is a letter of its own that comes after "z". So the sample gets an attribute and a part
    /// that start with it, which Danish sorts after the others, and other cultures before them.
    /// </summary>
    [Test]
    public async Task OutputDoesNotDependOnTheCulture()
    {
        var files = SampleData.All
            .Select(_ => new DataFile(
                _.Type,
                _.GetText().ToString()
                    .Replace(":align", ":aalign")
                    .Replace("ImagePart", "AaImagePart")))
            .ToList();

        var invariant = Generate(CultureInfo.InvariantCulture);
        var danish = Generate(new("da-DK"));

        await Assert.That(invariant["Linq.NoNamespace.g.cs"]).Contains("XName aalign");
        await Assert.That(invariant.Keys).Contains("Part_AaImagePart.g.cs");

        foreach (var name in invariant.Keys)
        {
            await Assert.That(danish[name]).IsEqualTo(invariant[name]);
        }

        await Assert.That(danish.Count).IsEqualTo(invariant.Count);

        Dictionary<string, string> Generate(CultureInfo culture)
        {
            var previous = CultureInfo.CurrentCulture;
            CultureInfo.CurrentCulture = culture;

            try
            {
                return GeneratorRunner.Run(files, GeneratorRunner.AllSwitches)
                    .GetResult().GeneratedSources
                    .ToDictionary(_ => _.HintName, _ => _.SourceText.ToString());
            }
            finally
            {
                CultureInfo.CurrentCulture = previous;
            }
        }
    }

    /// <summary>
    /// The fields of a class can't differ by case alone, so one of them gets an underscore. Which one is part of
    /// the public API.
    /// </summary>
    [Test]
    public async Task LinqNamesThatOnlyDifferByCaseKeepTheLowerCaseOne()
    {
        var files = SampleData.All
            .Select(_ => new DataFile(_.Type, _.GetText().ToString().Replace("s:version", "s:Text")));

        var linq = GeneratorRunner.Run(files, ["Linq"]).GetFile("Linq.S.g.cs");

        await Assert.That(linq).Contains("public static readonly XName text = ");
        await Assert.That(linq).Contains("public static readonly XName Text_ = ");
    }

    [Test]
    public async Task OnlyTheAttributeIsGeneratedByDefault()
    {
        var driver = GeneratorRunner.Run(SampleData.All, []);

        await Assert.That(driver.GetResult().GeneratedSources.Select(_ => _.HintName)).IsEquivalentTo([GeneratorRunner.AttributeFile]);
        await Assert.That(driver.GetFile(GeneratorRunner.AttributeFile)).Contains("internal sealed class OpenXmlPackageAttribute : Attribute");
    }

    [Test]
    [Arguments("true", true)]
    [Arguments("True", true)]
    [Arguments("false", false)]
    [Arguments("yes", false)]
    [Arguments("", false)]
    public async Task SwitchesAreBooleans(string value, bool generates)
    {
        var driver = GeneratorRunner
            .CreateDriver(SampleData.All, new Dictionary<string, string>
            {
                ["NamespaceLookup"] = value
            })
            .RunGenerators(GeneratorRunner.CreateCompilation(string.Empty));

        await Assert.That(driver.GetFileNames().Any()).IsEqualTo(generates);
    }

    [Test]
    public async Task GeneratedFilesHaveNoSyntaxErrors()
    {
        var driver = GeneratorRunner.Run(SampleData.All, GeneratorRunner.AllSwitches, PackageTests.Source);

        var errors = driver.GetRunResult().GeneratedTrees
            .SelectMany(_ => _.GetDiagnostics())
            .Where(_ => _.Severity == DiagnosticSeverity.Error);

        await Assert.That(errors).IsEmpty();
        await Assert.That(driver.GetFileNames().Count()).IsGreaterThan(10);
    }

    /// <summary>
    /// The files are written in several places, and each has to start them the same way.
    /// </summary>
    [Test]
    public async Task EveryFileStartsWithTheSameTwoLines()
    {
        var sources = GeneratorRunner.Run(SampleData.All, GeneratorRunner.AllSwitches, PackageTests.Source)
            .GetResult().GeneratedSources;

        foreach (var source in sources)
        {
            var lines = source.SourceText.Lines;

            await Assert.That(lines[0].ToString()).IsEqualTo("// <auto-generated />").Because(source.HintName);
            await Assert.That(lines[1].ToString()).IsEqualTo("#pragma warning disable").Because(source.HintName);
            await Assert.That(lines[2].ToString()).IsEmpty().Because(source.HintName);
        }

        await Assert.That(sources.Select(_ => _.HintName)).Contains(GeneratorRunner.AttributeFile);
        await Assert.That(sources.Length).IsGreaterThan(10);
    }

    [Test]
    public async Task NothingIsGeneratedWithoutData()
    {
        var driver = GeneratorRunner.Run([], GeneratorRunner.AllSwitches);

        await Assert.That(driver.GetResult().Exception).IsNull();
        await Assert.That(driver.GetFileNames()).IsEmpty();
    }

    [Test]
    [Arguments(null)]
    [Arguments("Other")]
    [Arguments("namespace")]
    public async Task FilesWithoutAKnownTypeAreIgnored(string? type)
    {
        var driver = GeneratorRunner.Run([new(type, "not json")], GeneratorRunner.AllSwitches);

        await Assert.That(driver.GetResult().Exception).IsNull();
        await Assert.That(driver.GetFileNames()).IsEmpty();
    }

    [Test]
    public async Task NamespacesCanBeSplitAcrossFiles()
    {
        var driver = GeneratorRunner.Run(
            [
                new("Namespace", """[{ "Prefix": "one", "Uri": "http://one" }]"""),
                new("Namespace", """[{ "Prefix": "two", "Uri": "http://two" }]"""),
            ],
            ["NamespaceLookup"]);

        var file = driver.GetFile("Namespaces.g.cs");
        await Assert.That(file).Contains("""{ "one", "http://one" }""");
        await Assert.That(file).Contains("""{ "two", "http://two" }""");
    }

    [Test]
    public async Task SchemasWithoutTypesAreSkipped()
    {
        var files = SampleData.Replace(SampleData.ExtraSchema, new("Schema", """{ "TargetNamespace": "urn:sample-org:extra" }"""))
            .Where(_ => _ != SampleData.MainSchema);

        var driver = GeneratorRunner.Run(files, ["Schemas"]);

        await Assert.That(driver.GetResult().Exception).IsNull();
        await Assert.That(driver.GetFileNames()).IsEmpty();
    }
}
