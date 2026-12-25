using System.Text.Json;
using Microsoft.CodeAnalysis;

namespace OfficeOpenXml.Generator.Tests;

/// <summary>
/// Mistakes in the data files have to be reported, instead of leaving code out without saying so.
/// </summary>
public class MalformedDataTests
{
    [Test]
    [Arguments("Namespace")]
    [Arguments("Part")]
    [Arguments("Schema")]
    [Arguments("Schematron")]
    [Arguments("TypedNamespace")]
    [Arguments("TypedSchema")]
    public async Task InvalidJson(string type)
    {
        // On its second line, to see that the line is there too
        var driver = GeneratorRunner.Run([.. SampleData.All, new(type, "\nnot json")], GeneratorRunner.AllSwitches);

        await AssertNamesTheFile(driver, type, line: 1);
    }

    /// <summary>
    /// JSON that is valid, but an object where the file has a list, or a list where it has an object.
    /// </summary>
    [Test]
    [Arguments("Namespace", "{}")]
    [Arguments("Part", "[]")]
    [Arguments("Schema", "[]")]
    [Arguments("Schematron", "{}")]
    [Arguments("TypedNamespace", "{}")]
    [Arguments("TypedSchema", "{}")]
    public async Task JsonOfAnotherType(string type, string json)
    {
        var driver = GeneratorRunner.Run([.. SampleData.All, new(type, json)], GeneratorRunner.AllSwitches);

        await AssertNamesTheFile(driver, type, line: 0);
    }

    /// <summary>
    /// A build only shows the type and the message of the exception, and there are more than 400 data files.
    /// </summary>
    static async Task AssertNamesTheFile(GeneratorDriver driver, string type, int line)
    {
        var exception = await AssertFailed<InvalidDataException>(driver);
        await Assert.That(exception.InnerException).IsTypeOf<JsonException>();

        var inner = (JsonException) exception.InnerException!;

        await Assert.That(exception.Message).IsEqualTo($"The data file '{type}.json' can't be read: {inner.Message}");
        await Assert.That(inner.LineNumber).IsEqualTo(line);

        var warning = driver.GetResult().Diagnostics.Single();

        await Assert.That(warning.GetMessage()).Contains(exception.Message);
    }

    [Test]
    public async Task EmptyNamespaceEntry()
    {
        var driver = GeneratorRunner.Run([new("Namespace", "[null]")], ["NamespaceLookup"]);

        await AssertFailed<NullReferenceException>(driver);
    }

    [Test]
    public async Task DuplicatePart()
    {
        var driver = GeneratorRunner.Run([.. SampleData.All, new("Part", SampleData.ImagePart.GetText().ToString())], ["Parts"]);

        await AssertFailed<ArgumentException>(driver);
    }

    [Test]
    public async Task ChildPartWithoutAFile()
    {
        var driver = GeneratorRunner.Run(SampleData.All.Where(_ => _ != SampleData.ImagePart), ["Parts"]);

        await AssertFailed<KeyNotFoundException>(driver);
    }

    [Test]
    public async Task ChildElementWithoutAType()
    {
        var driver = GeneratorRunner.Run(SampleData.All.Where(_ => _ != SampleData.ExtraSchema), ["Schemas"]);

        await AssertFailed<KeyNotFoundException>(driver);
    }

    [Test]
    public async Task UnknownSimpleType()
    {
        var schema = new DataFile(
            "Schema",
            """
            {
              "TargetNamespace": "urn:sample-org:extra",
              "Types": [
                {
                  "Name": "s14:CT_Effect/s14:effect",
                  "Summary": "Sample effect.",
                  "BaseClass": "OpenXmlLeafTextElement",
                  "IsLeafText": true
                }
              ]
            }
            """);

        var driver = GeneratorRunner.Run(SampleData.Replace(SampleData.ExtraSchema, schema), ["Schemas"]);

        var exception = await AssertFailed<InvalidOperationException>(driver);
        await Assert.That(exception.Message).Contains("s14:CT_Effect");
    }

    [Test]
    [Arguments("s:CT_Effect")]
    [Arguments("s:CT_Effect/s:effect/s:extra")]
    public async Task ElementNameWithoutTwoParts(string name)
    {
        var typed = new DataFile("TypedSchema", $$"""[{ "Name": "{{name}}", "ClassName": "Effect" }]""");

        var driver = GeneratorRunner.Run([typed], ["Schemas"]);

        await AssertFailed<InvalidOperationException>(driver);
    }

    /// <summary>
    /// SchemaCorrections expects a type in this namespace that it can correct.
    /// </summary>
    [Test]
    public async Task CorrectionThatNoLongerMatches()
    {
        var schema = new DataFile(
            "Schema",
            """{ "TargetNamespace": "http://schemas.openxmlformats.org/spreadsheetml/2006/main", "Types": [] }""");

        var driver = GeneratorRunner.Run([schema], ["Schemas"]);

        var exception = await AssertFailed<InvalidOperationException>(driver);
        await Assert.That(exception.Message).Contains("x:CT_Filters/x:filters");
    }

    static async Task<TException> AssertFailed<TException>(GeneratorDriver driver)
        where TException : Exception
    {
        var result = driver.GetResult();

        await Assert.That(result.Exception).IsAssignableTo<TException>();

        // The warning is how a build shows it
        await Assert.That(result.Diagnostics.Select(_ => _.Id)).IsEquivalentTo(["CS8785"]);

        return (TException) result.Exception!;
    }
}
