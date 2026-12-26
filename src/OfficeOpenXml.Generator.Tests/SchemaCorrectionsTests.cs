using OfficeOpenXml.Generator.Models;
using TUnit.Assertions.Enums;

namespace OfficeOpenXml.Generator.Tests;

/// <summary>
/// The schema files are kept the same as upstream's, so their mistakes are corrected as they are read.
/// </summary>
public class SchemaCorrectionsTests
{
    const string spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string filters = "x:CT_Filters/x:filters";

    // As it is in the schema files
    const string choice =
        """
        {
          "Kind": "Choice",
          "Items": [
            { "Name": "x14:CT_Filter/x14:filter", "Occurs": [ {} ], "InitialVersion": "Office2010" },
            { "Name": "x:CT_Filter/x:filter", "Occurs": [ {} ] },
            { "Name": "x:CT_DateGroupItem/x:dateGroupItem", "Occurs": [ {} ] }
          ]
        }
        """;

    // As upstream's pull request 2146 would make it
    const string sequence =
        """
        {
          "Kind": "Sequence",
          "Items": [
            {
              "Kind": "Choice",
              "Occurs": [ { "Max": 1 } ],
              "Items": [
                { "Name": "x14:CT_Filter/x14:filter", "Occurs": [ {} ], "InitialVersion": "Office2010" },
                { "Name": "x:CT_Filter/x:filter", "Occurs": [ {} ] }
              ]
            },
            { "Name": "x:CT_DateGroupItem/x:dateGroupItem", "Occurs": [ {} ] }
          ]
        }
        """;

    [Test]
    public async Task FiltersCanHaveValuesAndThenDates()
    {
        var type = Read(spreadsheet, Type(filters, choice)).Types.Single();

        await Assert.That(Describe(type.Particle!)).IsEqualTo(
            "Sequence 1..1 (Choice 0..1 (x14:filter 0..0 Office2010, x:filter 0..0 Office2007), x:dateGroupItem 0..0 Office2007)");

        await Assert.That(type.KnownChildren.Select(_ => _.ToString())).IsEquivalentTo(
            [
                "x:CT_DateGroupItem/x:dateGroupItem",
                "x:CT_Filter/x:filter",
                "x14:CT_Filter/x14:filter",
            ],
            CollectionOrdering.Matching);
    }

    /// <summary>
    /// The correction gives what the corrected data would give.
    /// </summary>
    [Test]
    public async Task CorrectedFiltersAreTheSameAsCorrectedData()
    {
        var corrected = Read(spreadsheet, Type(filters, choice)).Types.Single();
        var data = Read("http://sample.org/main", Type(filters, sequence)).Types.Single();

        await Assert.That(Describe(corrected.Particle!)).IsEqualTo(Describe(data.Particle!));
    }

    [Test]
    public async Task OtherNamespacesAreLeftAlone()
    {
        var type = Read("http://sample.org/main", Type(filters, choice)).Types.Single();

        await Assert.That(Describe(type.Particle!)).IsEqualTo(
            "Choice 1..1 (x14:filter 0..0 Office2010, x:filter 0..0 Office2007, x:dateGroupItem 0..0 Office2007)");
    }

    [Test]
    public async Task OtherTypesAreLeftAlone()
    {
        var types = Read(spreadsheet, Type(filters, choice), Type("x:CT_Other/x:other", choice)).Types.ToList();

        await Assert.That(Describe(types[0].Particle!)).StartsWith("Sequence");
        await Assert.That(Describe(types[1].Particle!)).StartsWith("Choice");
    }

    /// <summary>
    /// When upstream corrects the data, the correction has to go. It fails, so that this is noticed.
    /// </summary>
    [Test]
    public async Task FailsWhenTheDataWasCorrected()
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => Read(spreadsheet, Type(filters, sequence)));

        await Assert.That(exception.Message).Contains(filters);
        await Assert.That(exception.Message).Contains(nameof(SchemaCorrections));
    }

    [Test]
    public async Task FailsWhenTheTypeIsGone()
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => Read(spreadsheet, Type("x:CT_Other/x:other", choice)));

        await Assert.That(exception.Message).Contains(filters);
    }

    [Test]
    public async Task FailsWhenTheTypeHasNoParticle()
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => Read(spreadsheet, $$"""{ "Name": "{{filters}}", "Summary": "", "BaseClass": "" }"""));

        await Assert.That(exception.Message).Contains(filters);
    }

    static string Type(string name, string particle) =>
        $$"""{ "Name": "{{name}}", "Summary": "", "BaseClass": "", "Particle": {{particle}} }""";

    static SchemaNamespace Read(string targetNamespace, params string[] types)
    {
        var json = $$"""{ "TargetNamespace": "{{targetNamespace}}", "Types": [ {{string.Join(", ", types)}} ] }""";

        return OpenXmlGeneratorDataSource.Deserialize<SchemaNamespace>(json.ToCharArray())!;
    }

    /// <summary>
    /// A particle on one line, with how often each part can occur and the version of each element.
    /// </summary>
    static string Describe(Particle particle)
    {
        var occurs = particle.Occurs.Single();
        var times = $"{occurs.Min}..{occurs.Max}";

        return particle.Kind == ParticleType.Element
            ? $"{particle.Name!.QName} {times} {particle.InitialVersion}"
            : $"{particle.Kind} {times} ({string.Join(", ", particle.Items.Select(Describe))})";
    }
}
