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
    const string drawing = "http://schemas.microsoft.com/office/drawing/2010/main";
    const string math = "a14:CT_TextMath/a14:m";

    const string officeMath = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    const string run = "m:CT_R/m:r";
    const string control = "m:CT_CtrlPr/m:ctrlPr";

    const string protectedRange = "x:CT_ProtectedRange/x:protectedRange";
    const string securityDescriptor = "xsd:string/x:securityDescriptor";

    const string workbook = "x:CT_Workbook/x:workbook";
    const string revision = "xr:CT_RevisionPtr/xr:revisionPtr";
    const string workbookExtension = "x:CT_WorkbookExtension/x:ext";
    const string features = "xcalcf:CT_CalcFeatures/xcalcf:calcFeatures";

    const string drawingMain = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const string graphicData = "a:CT_GraphicalObjectData/a:graphicData";
    const string chart = "cx:CT_RelId/cx:chart";
    const string model3D = "am3d:CT_Model3D/am3d:model3d";

    const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string defaultRun = "w:CT_RPrBaseStyleable/w:rPr";
    const string styleRun = "w:CT_RPrStyle/w:rPr";
    const string listRun = "w:CT_RPrList/w:rPr";

    const string diagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    const string diagramExtension = "dgm:CT_DiagramDefinitionExtension/dgm:ext";
    const string diagramList = "dgm:CT_DiagramDefinitionExtensionList/dgm:extLst";

    const string model = "http://schemas.microsoft.com/office/drawing/2017/model3d";
    const string modelExtension = "am3d:CT_Model3DExtension/am3d:ext";
    const string modelList = "am3d:CT_Model3DExtensionList/am3d:extLst";

    // As they are in the schema files, with fewer of the elements of Word
    const string runParticle =
        """
        {
          "Kind": "Sequence",
          "Items": [
            { "Name": "m:CT_RPR/m:rPr", "Occurs": [ { "Max": 1 } ] },
            { "Kind": "Group", "Occurs": [ { "Max": 1 } ], "Items": [ { "Kind": "Sequence", "Items": [ { "Name": "w:CT_RPr/w:rPr" } ] } ] },
            { "Kind": "Choice", "Occurs": [ {} ], "Items": [ { "Name": "m:CT_Text/m:t", "Occurs": [ { "Max": 1 } ] } ] }
          ]
        }
        """;

    const string controlParticle =
        """
        {
          "Kind": "Sequence",
          "Items": [
            {
              "Kind": "Group",
              "Occurs": [ { "Max": 1 } ],
              "Items": [ { "Kind": "Choice", "Items": [ { "Name": "w:CT_RPr/w:rPr" }, { "Name": "w:CT_MathCtrlIns/w:ins" } ] } ]
            }
          ]
        }
        """;

    // As it is in the schema files
    const string leaf = $$"""{ "Name": "{{math}}", "Summary": "", "BaseClass": "OpenXmlLeafElement", "IsLeafElement": true }""";

    // As it is in the schema files, without its attributes
    const string protectedRangeLeaf = $$"""{ "Name": "{{protectedRange}}", "Summary": "", "BaseClass": "OpenXmlLeafElement", "IsLeafElement": true }""";

    // As it is in the schema files, with fewer of its elements
    const string workbookParticle =
        """
        {
          "Kind": "Sequence",
          "Items": [
            { "Name": "x:CT_WorkbookPr/x:workbookPr", "Occurs": [ { "Max": 1 } ] },
            { "Name": "x15ac:CT_AbsolutePath/x15ac:absPath", "Occurs": [ { "Max": 1 } ], "InitialVersion": "Office2013" },
            { "Name": "x:CT_WorkbookProtection/x:workbookProtection", "Occurs": [ { "Max": 1 } ] }
          ]
        }
        """;

    // As it is in the schema files, with fewer of its elements
    const string workbookExtensionParticle =
        """
        {
          "Kind": "Choice",
          "Items": [
            { "Name": "x14:CT_SlicerCaches/x14:slicerCaches", "InitialVersion": "Office2010" },
            { "Kind": "Any", "Namespace": "##other" }
          ]
        }
        """;

    // As it is in the schema files, with fewer of its elements
    const string graphicElements = """[ "c:CT_RelId/c:chart", "dgm:CT_RelIds/dgm:relIds" ]""";

    const string workbookChildren =
        """
        [
          { "Name": "x:CT_WorkbookPr/x:workbookPr", "PropertyName": "WorkbookProperties" },
          { "Name": "x15ac:CT_AbsolutePath/x15ac:absPath", "PropertyName": "AbsolutePath" },
          { "Name": "x:CT_WorkbookProtection/x:workbookProtection", "PropertyName": "WorkbookProtection" }
        ]
        """;

    // As it is in the schema files for a style, with fewer of its elements
    const string runPropertiesParticle =
        """
        {
          "Kind": "Sequence",
          "Items": [
            {
              "Kind": "Group",
              "Items": [
                {
                  "Kind": "Sequence",
                  "Items": [
                    {
                      "Kind": "Group",
                      "Items": [
                        {
                          "Kind": "Sequence",
                          "Items": [
                            { "Name": "w:CT_OnOff/w:b", "Occurs": [ { "Max": 1 } ] },
                            { "Name": "w:CT_OnOff/w:specVanish", "Occurs": [ { "Max": 1 } ] }
                          ]
                        }
                      ]
                    }
                  ]
                }
              ]
            },
            { "Kind": "Group", "Occurs": [ { "Max": 1 } ], "Items": [ { "Kind": "Sequence", "Items": [ { "Name": "w:CT_RPrChange/w:rPrChange", "Occurs": [ { "Max": 1 } ] } ] } ] }
          ]
        }
        """;

    const string runPropertiesChildren =
        """
        [
          { "Name": "w:CT_OnOff/w:b", "PropertyName": "Bold" },
          { "Name": "w:CT_OnOff/w:specVanish", "PropertyName": "SpecVanish" },
          { "Name": "w:CT_RPrChange/w:rPrChange", "PropertyName": "RunPropertiesChange" }
        ]
        """;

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
        var type = ReadSpreadsheet(Type(filters, choice)).Types[0];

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
        var corrected = ReadSpreadsheet(Type(filters, choice)).Types[0];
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
        var types = ReadSpreadsheet(Type(filters, choice), Type("x:CT_Other/x:other", choice)).Types;

        await Assert.That(Describe(types[0].Particle!)).StartsWith("Sequence");
        await Assert.That(Describe(types[1].Particle!)).StartsWith("Choice");
    }

    /// <summary>
    /// When upstream corrects the data, the correction has to go. It fails, so that this is noticed.
    /// </summary>
    [Test]
    public async Task FailsWhenTheDataWasCorrected()
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => ReadSpreadsheet(Type(filters, sequence)));

        await Assert.That(exception.Message).Contains(filters);
        await Assert.That(exception.Message).Contains(nameof(SchemaCorrections));
    }

    [Test]
    public async Task FailsWhenTheTypeIsGone()
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => ReadSpreadsheet(Type("x:CT_Other/x:other", choice)));

        await Assert.That(exception.Message).Contains(filters);
    }

    [Test]
    public async Task FailsWhenTheTypeHasNoParticle()
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => ReadSpreadsheet($$"""{ "Name": "{{filters}}", "Summary": "", "BaseClass": "" }"""));

        await Assert.That(exception.Message).Contains(filters);
    }

    [Test]
    public async Task MathHasOneOfThreeChildren()
    {
        var type = Read(drawing, leaf).Types.Single();

        await Assert.That(Describe(type.Particle!)).IsEqualTo(
            "Choice 1..1 (m:oMathPara 1..1 Office2007, m:oMath 1..1 Office2007, m:mathPr 1..1 Office2007)");

        await Assert.That(type.Children.Select(_ => $"{_.PropertyName} {_.Name}")).IsEquivalentTo(
            [
                "MathParagraph m:CT_OMathPara/m:oMathPara",
                "OfficeMath m:CT_OMath/m:oMath",
                "MathProperties m:CT_MathPr/m:mathPr",
            ],
            CollectionOrdering.Matching);

        await Assert.That(type.IsLeafElement).IsFalse();
        await Assert.That(type.BaseClass).IsEqualTo("OpenXmlCompositeElement");
        await Assert.That(type.CompositeType).IsEqualTo(ParticleOrderType.OneChoice);
    }

    /// <summary>
    /// As upstream's pull request 1941 would make it, which leaves out two of the three.
    /// </summary>
    [Test]
    public async Task FailsWhenMathWasCorrected()
    {
        const string corrected =
            $$"""
              {
                "Name": "{{math}}",
                "Summary": "",
                "CompositeType": "OneSequence",
                "BaseClass": "OpenXmlCompositeElement",
                "Children": [ { "Name": "m:CT_OMath/m:oMath", "PropertyName": "OfficeMath" } ],
                "Particle": { "Kind": "Sequence", "Items": [ { "Name": "m:CT_OMath/m:oMath" } ] }
              }
              """;

        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => Read(drawing, corrected));

        await Assert.That(exception.Message).Contains(math);
        await Assert.That(exception.Message).Contains(nameof(SchemaCorrections));
    }

    [Test]
    public async Task MathIsFormattedAsInWordOrInDrawings()
    {
        var types = Read(officeMath, Type(run, runParticle), Type(control, controlParticle)).Types;

        await Assert.That(Describe(types[0].Particle!)).IsEqualTo(
            "Sequence 1..1 (m:rPr 0..1 Office2007, Choice 0..1 (w:rPr 1..1 Office2007, a:rPr 1..1 Office2010), Choice 0..0 (m:t 0..1 Office2007))");
        await Assert.That(types[0].Children.Select(_ => $"{_.PropertyName} {_.Name}"))
            .IsEquivalentTo(["DrawingRunProperties a:CT_TextCharacterProperties/a:rPr"], CollectionOrdering.Matching);

        await Assert.That(Describe(types[1].Particle!)).IsEqualTo(
            "Sequence 1..1 (Group 0..1 (Choice 1..1 (w:rPr 1..1 Office2007, w:ins 1..1 Office2007, a:rPr 1..1 Office2010)))");
        await Assert.That(types[1].Children.Select(_ => $"{_.PropertyName} {_.Name}"))
            .IsEquivalentTo([" a:CT_TextCharacterProperties/a:rPr"], CollectionOrdering.Matching);
    }

    [Test]
    [Arguments(run)]
    [Arguments(control)]
    public async Task FailsWhenTheFormatOfMathWasCorrected(string name)
    {
        const string word = "w:CT_RPr/w:rPr";
        const string both = $$"""{{word}}" }, { "Name": "a:CT_TextCharacterProperties/a:rPr""";

        var corrected = Read(
            "http://sample.org/main",
            Type(run, runParticle.Replace(word, both)),
            Type(control, controlParticle.Replace(word, both)));

        await Assert.That(corrected.Types.Count).IsEqualTo(2);

        var exception = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(
                officeMath,
                Type(run, name == run ? runParticle.Replace(word, both) : runParticle),
                Type(control, name == control ? controlParticle.Replace(word, both) : controlParticle)));

        await Assert.That(exception.Message).Contains(name);
    }

    [Test]
    public async Task ProtectedRangesHaveDescriptors()
    {
        var types = ReadSpreadsheet(Type(filters, choice)).Types;

        await Assert.That(types.Select(_ => _.Name.ToString()))
            .IsEquivalentTo([filters, protectedRange, workbook, workbookExtension, securityDescriptor], CollectionOrdering.Matching);

        var range = types[1];
        await Assert.That(Describe(range.Particle!)).IsEqualTo("Sequence 1..1 (x:securityDescriptor 0..0 Office2007)");
        await Assert.That(range.IsLeafElement).IsFalse();
        await Assert.That(range.BaseClass).IsEqualTo("OpenXmlCompositeElement");

        // Without a property, because there can be many, and the attribute has one with that name
        await Assert.That(range.Children.Select(_ => $"{_.PropertyName} {_.Name}"))
            .IsEquivalentTo([$" {securityDescriptor}"], CollectionOrdering.Matching);

        await Assert.That(types[4].BaseClass).IsEqualTo("OpenXmlLeafTextElement");
        await Assert.That(types[4].IsLeafText).IsTrue();
    }

    [Test]
    public async Task FailsWhenProtectedRangesWereCorrected()
    {
        const string descriptors = $$"""{ "Kind": "Sequence", "Items": [ { "Name": "{{securityDescriptor}}", "Occurs": [ {} ] } ] }""";

        var exception = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(spreadsheet, Type(filters, choice), Type(protectedRange, descriptors)));

        await Assert.That(exception.Message).Contains(protectedRange);
    }

    [Test]
    public async Task WorkbooksHaveRevisions()
    {
        var type = ReadSpreadsheet(Type(filters, choice)).Types.Single(_ => _.Name.ToString() == workbook);

        await Assert.That(Describe(type.Particle!)).IsEqualTo(
            "Sequence 1..1 (x:workbookPr 0..1 Office2007, x15ac:absPath 0..1 Office2013, xr:revisionPtr 0..1 Office2016, x:workbookProtection 0..1 Office2007)");
        await Assert.That(type.Children.Select(_ => _.Name.QName.ToString()))
            .IsEquivalentTo(["x:workbookPr", "x15ac:absPath", "xr:revisionPtr", "x:workbookProtection"], CollectionOrdering.Matching);

        // Without a property, because it is only for Excel
        await Assert.That(type.Children[2].PropertyName).IsNull();
    }

    [Test]
    public async Task ExtensionsOfWorkbooksHaveFeatures()
    {
        var type = ReadSpreadsheet(Type(filters, choice)).Types.Single(_ => _.Name.ToString() == workbookExtension);

        // Before the one that is any element
        await Assert.That(Describe(type.Particle!)).IsEqualTo(
            "Choice 1..1 (x14:slicerCaches 1..1 Office2010, xcalcf:calcFeatures 1..1 Office2019, Any 1..1 ())");
        await Assert.That(type.Children.Select(_ => $"{_.PropertyName} {_.Name}"))
            .IsEquivalentTo([$"CalcFeatures {features}"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task FailsWhenWorkbooksWereCorrected()
    {
        var ofWorkbook = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(
                spreadsheet,
                Type(filters, choice),
                protectedRangeLeaf,
                Type(workbook, workbookParticle.Replace("x:CT_WorkbookPr/x:workbookPr", revision), workbookChildren),
                Type(workbookExtension, workbookExtensionParticle)));
        await Assert.That(ofWorkbook.Message).Contains(workbook);

        var ofExtension = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(
                spreadsheet,
                Type(filters, choice),
                protectedRangeLeaf,
                Type(workbook, workbookParticle, workbookChildren),
                Type(workbookExtension, workbookExtensionParticle.Replace("x14:CT_SlicerCaches/x14:slicerCaches", features))));
        await Assert.That(ofExtension.Message).Contains(workbookExtension);
    }

    [Test]
    public async Task GraphicsHaveChartsAndModels()
    {
        var type = Read(drawingMain, Graphic(graphicElements)).Types.Single();

        await Assert.That(type.AdditionalElements.Select(_ => _.ToString())).IsEquivalentTo(
            [
                "c:CT_RelId/c:chart",
                "dgm:CT_RelIds/dgm:relIds",
                chart,
                model3D,
            ],
            CollectionOrdering.Matching);
        await Assert.That(type.Children.Select(_ => $"{_.PropertyName} {_.Name}"))
            .IsEquivalentTo([$" {chart}", $" {model3D}"], CollectionOrdering.Matching);
        await Assert.That(Describe(type.Particle!)).IsEqualTo("Sequence 1..1 (Any 0..0 ())");
    }

    [Test]
    [Arguments("[]")]
    [Arguments($"""[ "{chart}" ]""")]
    [Arguments($"""[ "{model3D}" ]""")]
    public async Task FailsWhenGraphicsWereCorrected(string elements)
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => Read(drawingMain, Graphic(elements)));

        await Assert.That(exception.Message).Contains(graphicData);
    }

    [Test]
    [Arguments(defaultRun)]
    [Arguments(styleRun)]
    [Arguments(listRun)]
    public async Task RunPropertiesHaveEffects(string name)
    {
        var type = ReadRunProperties().Types.Single(_ => _.Name.ToString() == name);

        await Assert.That(Describe(type.Particle!)).IsEqualTo(
            "Sequence 1..1 (Group 1..1 (Sequence 1..1 (" +
            "Group 1..1 (Sequence 1..1 (w:b 0..1 Office2007, w:specVanish 0..1 Office2007)), " +
            "Group 1..1 (Sequence 1..1 (w14:glow 0..1 Office2010, w14:shadow 0..1 Office2010, w14:reflection 0..1 Office2010, " +
            "w14:textOutline 0..1 Office2010, w14:textFill 0..1 Office2010, w14:scene3d 0..1 Office2010, w14:props3d 0..1 Office2010)), " +
            "Group 1..1 (Sequence 1..1 (w14:ligatures 0..1 Office2010, w14:numForm 0..1 Office2010, w14:numSpacing 0..1 Office2010, " +
            "w14:stylisticSets 0..1 Office2010, w14:cntxtAlts 0..1 Office2010)))), " +
            "Group 0..1 (Sequence 1..1 (w:rPrChange 0..1 Office2007)))");

        await Assert.That(type.Children.Select(_ => _.PropertyName!)).IsEquivalentTo(
            [
                "Bold",
                "SpecVanish",
                "Glow",
                "Shadow14",
                "Reflection",
                "TextOutlineEffect",
                "FillTextEffect",
                "Scene3D",
                "Properties3D",
                "Ligatures",
                "NumberingFormat",
                "NumberSpacing",
                "StylisticSets",
                "ContextualAlternatives",
                "RunPropertiesChange",
            ],
            CollectionOrdering.Matching);
    }

    [Test]
    [Arguments(defaultRun)]
    [Arguments(styleRun)]
    [Arguments(listRun)]
    public async Task FailsWhenRunPropertiesWereCorrected(string name)
    {
        var withEffect = runPropertiesParticle.Replace("w:CT_OnOff/w:b", "w14:CT_Ligatures/w14:ligatures");
        var withoutLast = runPropertiesParticle.Replace("w:CT_OnOff/w:specVanish", "w:CT_OnOff/w:oMath");

        foreach (var particle in new[] {withEffect, withoutLast})
        {
            var exception = Assert.ThrowsExactly<InvalidOperationException>(() => ReadRunProperties(name, particle));

            await Assert.That(exception.Message).Contains(name);
        }
    }

    /// <summary>
    /// The type and its list are renamed together. How often it occurs and its version stay as they are.
    /// </summary>
    [Test]
    [Arguments(diagram, diagramExtension, diagramList, "Office2007")]
    [Arguments(model, modelExtension, modelList, "Office2019")]
    public async Task ExtensionsAreInTheDrawingNamespace(string targetNamespace, string extension, string list, string version)
    {
        var types = Read(targetNamespace, Type(extension, choice), ListOf(list, extension, version)).Types;
        var expected = $"{extension.Split('/')[0]}/a:ext";

        await Assert.That(types.Select(_ => _.Name.ToString())).IsEquivalentTo([expected, list], CollectionOrdering.Matching);
        await Assert.That(types[1].Children.Single().Name.ToString()).IsEqualTo(expected);
        await Assert.That(types[1].Particle!.Items.Single().Name!.ToString()).IsEqualTo(expected);
        await Assert.That(Describe(types[1].Particle!)).IsEqualTo($"Sequence 1..1 (a:ext 0..0 {version})");
    }

    [Test]
    [Arguments(diagram, diagramExtension, diagramList)]
    [Arguments(model, modelExtension, modelList)]
    public async Task FailsWhenExtensionsWereCorrected(string targetNamespace, string extension, string list)
    {
        var corrected = $"{extension.Split('/')[0]}/a:ext";

        var ofExtension = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(targetNamespace, Type(corrected, choice), ListOf(list, corrected)));
        await Assert.That(ofExtension.Message).Contains(extension);

        var ofList = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(targetNamespace, Type(extension, choice), ListOf(list, corrected)));
        await Assert.That(ofList.Message).Contains(list);
    }

    /// <summary>
    /// The classes of the types that are renamed keep their names, and the type that is added gets one.
    /// </summary>
    [Test]
    public async Task CorrectedTypesHaveClasses()
    {
        await Assert.That(ReadClasses((protectedRange, "ProtectedRange"), (filters, "Filters"))).IsEquivalentTo(
            [
                $"{protectedRange} ProtectedRange",
                $"{filters} Filters",
                $"{securityDescriptor} SecurityDescriptor",
            ],
            CollectionOrdering.Matching);

        await Assert.That(ReadClasses((diagramExtension, "First"), (modelExtension, "Second"), (diagramList, "Third"))).IsEquivalentTo(
            [
                "dgm:CT_DiagramDefinitionExtension/a:ext First",
                "am3d:CT_Model3DExtension/a:ext Second",
                $"{diagramList} Third",
            ],
            CollectionOrdering.Matching);
    }

    static string Type(string name, string particle, string children = "[]") =>
        $$"""{ "Name": "{{name}}", "Summary": "", "BaseClass": "", "Children": {{children}}, "Particle": {{particle}} }""";

    static string ListOf(string name, string item, string version = "Office2007") =>
        $$"""
          {
            "Name": "{{name}}",
            "Summary": "",
            "BaseClass": "",
            "Children": [ { "Name": "{{item}}" } ],
            "Particle": { "Kind": "Sequence", "Items": [ { "Name": "{{item}}", "Occurs": [ {} ], "InitialVersion": "{{version}}" } ] }
          }
          """;

    static IEnumerable<string> ReadClasses(params (string Name, string ClassName)[] classes)
    {
        var json = $"[ {string.Join(", ", classes.Select(_ => $$"""{ "Name": "{{_.Name}}", "ClassName": "{{_.ClassName}}" }"""))} ]";

        return OpenXmlGeneratorDataSource.Deserialize<StronglyTypedElement[]>(json.ToCharArray())!
            .Select(_ => $"{_.Name} {_.ClassName}");
    }

    // The types that are corrected after the filters have to be there too
    static SchemaNamespace ReadSpreadsheet(params string[] types) =>
        Read(
            spreadsheet,
            [
                .. types,
                protectedRangeLeaf,
                Type(workbook, workbookParticle, workbookChildren),
                Type(workbookExtension, workbookExtensionParticle),
            ]);

    static SchemaNamespace ReadRunProperties(string? changed = null, string particle = runPropertiesParticle) =>
        Read(
            word,
            [
                .. new[] {defaultRun, styleRun, listRun}
                    .Select(_ => Type(_, _ == changed ? particle : runPropertiesParticle, runPropertiesChildren)),
            ]);

    static string Graphic(string elements) =>
        $$"""
          {
            "Name": "{{graphicData}}",
            "Summary": "",
            "BaseClass": "",
            "AdditionalElements": {{elements}},
            "Particle": { "Kind": "Sequence", "Items": [ { "Kind": "Any", "Occurs": [ {} ] } ] }
          }
          """;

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
