using System.Text.Json;

namespace OfficeOpenXml.Generator.Tests;

/// <summary>
/// How schematron rules are translated to validation constraints. The rules have the shapes that the real data uses.
/// </summary>
public class SchematronTests
{
    [Test]
    public async Task Rules()
    {
        string[] rules =
        [
            // The generated name keeps the @, so this constraint never finds its attribute and never reports anything.
            // Fixing that makes validation report new errors for the real rules of this kind.
            "@s:id",
            "matches(@s:val, \".{1}\")",
            "@s:x >= 0",
            "@s:x >= 1 and @s:x <= 5",
            "@s:id = 1",
            "@s:id = 1 or @s:id = 2",
            "@s:val != 0",
            "string-length(@s:url) >= 1",
            "string-length(@s:url) <= 255",
            "@s:parent and @s:set = 1",
            "@s:percent and @s:type != top10",
            "@s:l and @s:s",
            "@s:start < @s:end",
            "@s:start <= @s:end",
            "(@s:x and @s:t = data) or @s:t != data",
            "(@s:ref3D = false and @s:nf = true) or @s:nf != true",
            "document(rels)//r:Relationship[@Id = current()/@r:id]",
            "document(rels)//r:Relationship[@Id = current()/@r:id]/@Type = 'http://sample.org/relationships/image'",
            "count(distinct-values(//s:document/@s:id)) = count(//s:document/@s:id)",
            "Index-of(document('Part:.')//s:shape/@s:id, @s:shapeId)",
            "@s:i < count(document('Part:.')//s:field) + 0",
        ];

        await VerifyConstraints(rules);
    }

    /// <summary>
    /// These rules from the real data are wrong, so other constraints are generated for them.
    /// </summary>
    [Test]
    public async Task CorrectedRules()
    {
        string[] rules =
        [
            "@x:cm < count(document('Part:/WorkbookPart/CellMetadataPart')//x:cellMetadata) + 0",
            "@x:vm < count(document('Part:/WorkbookPart/CellMetadataPart')//x:valueMetadata) + 0",
            "@x:s < count(document('Part:/WorkbookPart/WorkbookStylesPart')//x:cellStyle) + 0",
        ];

        await VerifyConstraints(rules);
    }

    [Test]
    [Arguments("All", "Office2007", "")]
    [Arguments("Word", "Office2007", " { Application = ApplicationType.Word }")]
    [Arguments("Excel, PowerPoint", "Office2007", " { Application = ApplicationType.Excel | ApplicationType.PowerPoint }")]
    [Arguments("All", "Office2010", " { Version = FileFormatVersions.Office2010 }")]
    [Arguments("Excel", "Office2010", " { Application = ApplicationType.Excel, Version = FileFormatVersions.Office2010 }")]
    public async Task ApplicationsAndVersions(string application, string version, string expected) =>
        await Assert.That(GetConstraints("@s:start < @s:end", application, version))
            .IsEquivalentTo([$"    builder.AddConstraint(new AttributeValueLessEqualToAnother(builder.CreateQName(\"s:start\"), builder.CreateQName(\"s:end\"), false){expected});"]);

    static async Task VerifyConstraints(string[] rules)
    {
        var constraints = rules.Select(_ => $"{_}\n{string.Join("\n", GetConstraints(_))}");

        await Verify(string.Join("\n\n", constraints));
    }

    static IEnumerable<string> GetConstraints(string rule, string application = "All", string version = "Office2007")
    {
        var schematron = new DataFile(
            "Schematron",
            $$"""[{ "Context": "s:document", "Test": {{JsonSerializer.Serialize(rule)}}, "App": "{{application}}", "Version": "{{version}}" }]""");

        return GeneratorRunner.Run(SampleData.Replace(SampleData.Schematrons, schematron), ["Schemas"])
            .GetFile("sample_org_main.g.cs")
            .Split('\n')
            .Where(_ => _.Contains("builder.AddConstraint("))
            .Select(_ => $"    {_.Trim()}");
    }
}
