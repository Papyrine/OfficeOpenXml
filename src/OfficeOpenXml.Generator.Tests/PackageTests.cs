namespace DocumentFormat.OpenXml.Generator.Tests;

/// <summary>
/// The features generated for classes with [OpenXmlPackage], which don't depend on any switch.
/// </summary>
public class PackageTests
{
    internal const string Source =
        """
        namespace Sample;

        public partial class WordprocessingDocument
        {
            [DocumentFormat.OpenXml.Generator.OpenXmlPackage("WordprocessingDocument")]
            private partial class PackageFeatures
            {
            }
        }
        """;

    private const string PartFactory = "Package_WordprocessingDocument_IPartFactoryFeature.g.cs";
    private const string RootElements = "Package_WordprocessingDocument_IRootElementFeature.g.cs";

    [Test]
    public async Task Features() =>
        await Verify(GeneratorRunner.Run(SampleData.All, [], Source))
            .IgnoreGeneratedResult(_ => _.HintName == GeneratorRunner.AttributeFile);

    [Test]
    public async Task NestedGenericTypes()
    {
        var driver = GeneratorRunner.Run(
            SampleData.All,
            [],
            """
            namespace Outer
            {
                namespace Inner
                {
                    public partial class First<T>
                        where T : class
                    {
                        public partial struct Second
                        {
                            public partial record Third
                            {
                                [DocumentFormat.OpenXml.Generator.OpenXmlPackage("WordprocessingDocument")]
                                private partial class Fourth<TKey, TValue>
                                    where TKey : struct
                                    where TValue : new()
                                {
                                }
                            }
                        }
                    }
                }
            }
            """);

        await Verify(driver)
            .IgnoreGeneratedResult(_ => _.HintName != PartFactory);
    }

    [Test]
    public async Task OnlyPartsThePackageReachesAreIncluded()
    {
        var driver = GeneratorRunner.Run(SampleData.All, [], Source);

        var factory = driver.GetFile(PartFactory);
        await Assert.That(factory).Contains("MainDocumentPart.RelationshipTypeConstant");
        await Assert.That(factory).Contains("NotesPart.RelationshipTypeConstant");
        await Assert.That(factory).Contains("ImagePart.RelationshipTypeConstant");
        await Assert.That(factory).DoesNotContain("SlidePart");
        await Assert.That(factory).DoesNotContain("VideoRelationship");
    }

    [Test]
    public async Task RootElementsOfOtherPartsAreExcluded()
    {
        var driver = GeneratorRunner.Run(SampleData.All, [], Source);

        var roots = driver.GetFile(RootElements);
        await Assert.That(roots).Contains("new Sample.Main.Document()");
        await Assert.That(roots).DoesNotContain("Sample.Main.Slide");

        // It has no part, so it can't be tied to one package
        await Assert.That(roots).Contains("new Sample.Main.Settings()");
    }

    [Test]
    [Arguments("PresentationDocument", "SlideCommentsPart")]
    [Arguments("SpreadsheetDocument", "WorksheetCommentsPart SpreadsheetPrinterSettingsPart")]
    [Arguments("WordprocessingDocument", "")]
    public async Task PartsOfOtherApplicationsAreExcluded(string package, string expected)
    {
        string[] parts = ["SlideCommentsPart", "WorksheetCommentsPart", "SpreadsheetPrinterSettingsPart"];
        var children = string.Join(",", parts.Select(_ => $$"""{ "ApiName": "{{_}}", "Name": "{{_}}" }"""));

        var driver = GeneratorRunner.Run(
            [
                new("Part", $$"""{ "Name": "{{package}}", "Base": "OpenXmlPackage", "Children": [{{children}}] }"""),
                .. parts.Select(_ => new DataFile("Part", $$"""{ "Name": "{{_}}", "Base": "OpenXmlPart" }""")),
            ],
            [],
            Source.Replace("\"WordprocessingDocument\"", $"\"{package}\""));

        var factory = driver.GetFile($"Package_{package}_IPartFactoryFeature.g.cs");
        await Assert.That(parts.Where(_ => factory.Contains(_)))
            .IsEquivalentTo(expected.Split([' '], StringSplitOptions.RemoveEmptyEntries));
    }

    [Test]
    public async Task PackagesWithoutDataHaveNoParts()
    {
        var driver = GeneratorRunner.Run([], [], Source);

        var factory = driver.GetFile(PartFactory);
        await Assert.That(factory).DoesNotContain("RelationshipTypeConstant");
        await Assert.That(factory).Contains("_ => default,");
    }

    [Test]
    public async Task ClassesWithoutTheAttributeAreIgnored()
    {
        var driver = GeneratorRunner.Run(SampleData.All, [], "namespace Sample; public partial class WordprocessingDocument;");

        await Assert.That(driver.GetFileNames()).IsEmpty();
    }

    [Test]
    public async Task NullPackageNamesAreIgnored()
    {
        var driver = GeneratorRunner.Run(SampleData.All, [], Source.Replace("\"WordprocessingDocument\"", "null"));

        await Assert.That(driver.GetResult().Exception).IsNull();
        await Assert.That(driver.GetFileNames()).IsEmpty();
    }
}
