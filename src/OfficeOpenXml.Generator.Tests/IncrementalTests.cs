using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;

namespace DocumentFormat.OpenXml.Generator.Tests;

/// <summary>
/// The generator runs on every key press in an IDE, so it must only do work when its input changes.
/// </summary>
public class IncrementalTests
{
    [Test]
    public async Task UnrelatedCodeDoesNotRegenerate()
    {
        var compilation = GeneratorRunner.CreateCompilation(PackageTests.Source);
        var driver = CreateDriver().RunGenerators(compilation);
        var before = driver.GetFileNames().ToList();

        driver = driver.RunGenerators(compilation.AddSyntaxTrees(CSharpSyntaxTree.ParseText("class Unrelated;")));

        await Assert.That(driver.GetFileNames()).IsEquivalentTo(before);
        await Assert.That(GetReasons(driver).Except([IncrementalStepRunReason.Cached, IncrementalStepRunReason.Unchanged])).IsEmpty();
    }

    [Test]
    public async Task ChangedDataRegenerates()
    {
        var compilation = GeneratorRunner.CreateCompilation(PackageTests.Source);
        var driver = CreateDriver().RunGenerators(compilation);
        var changed = new DataFile("Part", SampleData.ImagePart.GetText().ToString().Replace("relationships/image", "relationships/picture"));

        driver = driver
            .ReplaceAdditionalText(SampleData.ImagePart, changed)
            .RunGenerators(compilation);

        await Assert.That(driver.GetFile("Part_ImagePart.g.cs")).Contains("http://sample.org/relationships/picture");
        await Assert.That(GetReasons(driver)).Contains(IncrementalStepRunReason.Modified);
    }

    private static GeneratorDriver CreateDriver() =>
        GeneratorRunner.CreateDriver(SampleData.All, GeneratorRunner.AllSwitches.ToDictionary(_ => _, _ => "true"));

    private static IEnumerable<IncrementalStepRunReason> GetReasons(GeneratorDriver driver) =>
        driver.GetResult().TrackedOutputSteps
            .SelectMany(_ => _.Value)
            .SelectMany(_ => _.Outputs)
            .Select(_ => _.Reason);
}
