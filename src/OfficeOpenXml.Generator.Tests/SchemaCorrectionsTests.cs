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
    const string pivotExtension = "x:CT_PivotCacheDefinitionExtension/x:ext";
    const string clean = "xsd:boolean/xlpdsc:dataSourceClean";
    const string pivotTableExtension = "x:CT_pivotTableDefinitionExtension/x:ext";
    const string pivotDefaults = "xpdl:CT_PivotTableDefinition16/xpdl:pivotTableDefinition16";
    const string features = "xcalcf:CT_CalcFeatures/xcalcf:calcFeatures";
    const string links = "xxlnp:CT_ExternalLinksPr/xxlnp:externalLinksPr";
    const string extension = "x:CT_Extension/x:ext";
    const string richFilter = "xlrd2:CT_RichFilterColumn/xlrd2:filterColumn";
    const string richSort = "xlrd2:CT_RichSortCondition/xlrd2:richSortCondition";
    const string dynamicArray = "xda:CT_DynamicArrayProperties/xda:dynamicArrayProperties";
    const string icons = "xlsdti:CT_ShowDataTypeIcons/xlsdti:showDataTypeIcons";
    const string iconsOfView = "xlsdti:CT_ShowDataTypeIcons/xlsdti:showDataTypeIconsCustomSheetView";
    const string timeGroupings = "x16:CT_ModelTimeGroupings/x16:modelTimeGroupings";
    const string serverFormats = "x15:CT_PivotTableServerFormats/x15:pivotTableServerFormats";

    const string drawingMain = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const string graphicData = "a:CT_GraphicalObjectData/a:graphicData";
    const string chart = "cx:CT_RelId/cx:chart";
    const string model3D = "am3d:CT_Model3D/am3d:model3d";
    const string sectionZoom = "psez:CT_SectionZoom/psez:sectionZm";
    const string slideZoom = "pslz:CT_SlideZoom/pslz:sldZm";
    const string summaryZoom = "psuz:CT_SummaryZoom/psuz:summaryZm";
    const string drawingExtension = "a:CT_OfficeArtExtension/a:ext";
    const string layoutShape = "a:CT_ShapeProperties/dgm1612:spPr";
    const string rowId = "a16:CT_Identifier/a16:rowId";
    const string columnId = "a16:CT_Identifier/a16:colId";

    const string presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const string presentation2013 = "http://schemas.microsoft.com/office/powerpoint/2012/main";
    const string transition = "p:CT_SlideTransition/p:transition";
    const string morph = "p159:CT_MorphTransition/p159:morph";
    const string shapeExtension = "p:CT_ApplicationNonVisualDrawingPropsExtension/p:ext";
    const string isNarration = "p15:CT_IsNarration/p15:isNarration";
    const string designElement = "p16:CT_DesignElement/p16:designElem";
    const string classification = "p184:CT_ClassificationOutcome/p184:classification";
    const string designer = "p202:CT_DesignerDrawingProps/p202:designPr";
    const string propertiesExtension = "p:CT_PresentationPropertiesExtension/p:ext";
    const string readOnly = "p1710:CT_ReadonlyRecommended/p1710:readonlyRecommended";
    const string tracks = "p173:CT_TracksInfo/p173:tracksInfo";
    const string presentationExtension = "p:CT_Extension/p:ext";
    const string placeholderExtension = "p:CT_PlaceholderExtension/p:ext";
    const string placeholderType = "p232:CT_PlaceholderTypeExtension/p232:phTypeExt";
    const string commentExtension = "p188:CT_CommentPropertiesExtension/p:ext";

    const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string defaultRun = "w:CT_RPrBaseStyleable/w:rPr";
    const string styleRun = "w:CT_RPrStyle/w:rPr";
    const string listRun = "w:CT_RPrList/w:rPr";
    const string paragraph = "w:CT_PPr/w:pPr";
    const string earlierParagraph = "w:CT_PPrExtended/w:pPr";
    const string listParagraph = "w:CT_PPrBase/w:pPr";
    const string defaultParagraph = "w:CT_PPrBaseStyleable/w:pPr";
    const string styleParagraph = "w:CT_PPrStyle/w:pPr";
    const string collapsed = "w:CT_OnOff/w15:collapsed";
    const string width = "w:CT_TblWidth/";

    const string diagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    const string diagramExtension = "dgm:CT_DiagramDefinitionExtension/dgm:ext";
    const string diagramList = "dgm:CT_DiagramDefinitionExtensionList/dgm:extLst";

    const string chartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    const string wrongChartExtension = "c16r3:CT_DataDisplayOptions16/c:ext";
    const string chartExtension = "c:CT_ChartExtension/c:ext";
    const string chartList = "c:CT_ChartExtensionList/c:extLst";
    const string blank = "c16r3:CT_BooleanFalse/c16r3:dispNaAsBlank";
    const string pieExtension = "c:CT_PieChartExtension/c:ext";
    const string chart2012 = "http://schemas.microsoft.com/office/drawing/2012/chart";
    const string chartSpaceExtension = "c:CT_ChartSpaceExtension/c:ext";
    const string pivotSource = "c:CT_PivotSource/c15:pivotSource";
    const string pivotOptions = "c14:CT_PivotOptions/c15:pivotOptions";
    const string numberFormat = "c:CT_NumFmt/c15:numFmt";
    const string pictureOptions = "c:CT_PictureOptions/c:pictureOptions";
    const string bubbles = "c:CT_Boolean/c:bubble3D";

    const string model = "http://schemas.microsoft.com/office/drawing/2017/model3d";
    const string modelExtension = "am3d:CT_Model3DExtension/am3d:ext";
    const string modelList = "am3d:CT_Model3DExtensionList/am3d:extLst";

    const string levelAlignment = "w:ST_LevelJustification";
    const string tableAlignment = "w:ST_TblJc";
    const string textAnchor = "a:ST_TextAnchoringType";
    const string cellAlignment = "w:ST_VerticalTblJc";
    const string footnotePosition = "w:ST_FtnPos";
    const string captionPosition = "w:ST_CaptionPos";
    const string formatAction = "x:ST_FormatAction";
    const string masterRelation = "p:ST_TLTimeNodeMasterRelation";

    const string nonNegativeShort = "w:CT_NonNegativeShort/";

    const string smartTag = "w:CT_SmartTagRun/w:smartTag";
    const string customXml = "w:CT_CustomXmlRun/w:customXml";
    const string settings = "w:CT_Settings/w:settings";
    const string webSettings = "w:CT_WebSettings/w:webSettings";

    static readonly (string Name, string Type, string[] Attributes)[] lengths =
    [
        ("w:CT_FramePr/w:framePr", "UInt32Value", ["w:h"]),
        ("w:CT_TabStop/w:tab", "Int32Value", ["w:pos"]),
        ("w:CT_FitText/w:fitText", "UInt32Value", ["w:val"]),
        ("w:CT_TblWidthDxaNil/", "Int16Value", ["w:w"]),
        ("w:CT_TblWidthShort/w:tblInd", "Int32Value", ["w:w"]),
        ("w:CT_TblPPr/w:tblpPr", "Int16Value", ["w:leftFromText", "w:rightFromText", "w:topFromText", "w:bottomFromText", "w:tblpX", "w:tblpY"]),
        ("w:CT_Height/w:trHeight", "UInt32Value", ["w:val"]),
        ("w:CT_PageSz/w:pgSz", "UInt32Value", ["w:w", "w:h"]),
        ("w:CT_PageMar/w:pgMar", "UInt32Value", ["w:top", "w:right", "w:bottom", "w:left", "w:header", "w:footer", "w:gutter"]),
        ($"{nonNegativeShort}w:defaultTabStop", "Int16Value", ["w:val"]),
    ];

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

    // As it is in the schema files, with fewer extensions
    const string pivotExtensionParticle =
        """{ "Kind": "Choice", "Items": [ { "Name": "xsd:boolean/xlpar:autoRefresh", "InitialVersion": "Microsoft365" }, { "Kind": "Any", "Occurs": [ { "Max": 1 } ] } ] }""";

    const string pivotTableExtensionParticle =
        """{ "Kind": "Choice", "Items": [ { "Name": "x15:CT_PivotTableData/x15:pivotTableData", "InitialVersion": "Office2013" }, { "Kind": "Any", "Occurs": [ { "Max": 1 } ] } ] }""";

    // As it is in the schema files, with fewer transitions
    const string transitionParticle =
        """
        {
          "Kind": "Sequence",
          "Items": [
            {
              "Kind": "Choice",
              "Occurs": [ { "Max": 1 } ],
              "Items": [
                { "Name": "p:CT_InOutTransition/p:zoom" },
                { "Name": "p15:CT_PresetTransition/p15:prstTrans", "InitialVersion": "Office2013" }
              ]
            },
            { "Name": "p:CT_TransitionSoundAction/p:sndAc", "Occurs": [ { "Max": 1 } ] }
          ]
        }
        """;

    const string transitionChildren =
        """[ { "Name": "p:CT_InOutTransition/p:zoom" }, { "Name": "p15:CT_PresetTransition/p15:prstTrans" }, { "Name": "p:CT_TransitionSoundAction/p:sndAc" } ]""";

    // As it is in the schema files, with fewer extensions
    const string shapeExtensionParticle =
        """{ "Kind": "Choice", "Items": [ { "Name": "p14:CT_Media/p14:media", "InitialVersion": "Office2010" }, { "Kind": "Any", "Occurs": [ { "Max": 1 } ] } ] }""";

    const string propertiesExtensionParticle =
        """{ "Kind": "Choice", "Items": [ { "Name": "p15:CT_ChartTrackingRefBased/p15:chartTrackingRefBased", "InitialVersion": "Office2010" }, { "Kind": "Any", "Occurs": [ { "Max": 1 } ] } ] }""";

    // As it is in the schema files
    const string commentExtensionLeaf =
        $$"""
          {
            "Name": "{{commentExtension}}",
            "Summary": "",
            "CompositeType": "OneSequence",
            "BaseClass": "",
            "Children": [
              { "Name": "p228:CT_TaskDetails/p228:taskDetails", "PropertyName": "TaskDetails" },
              { "Name": "p223:CT_Reactions/p223:reactions", "PropertyName": "Reactions" }
            ],
            "Particle": {
              "Kind": "Sequence",
              "Items": [
                { "Name": "p228:CT_TaskDetails/p228:taskDetails", "Occurs": [ { "Max": 1 } ], "InitialVersion": "Microsoft365" },
                { "Name": "p223:CT_Reactions/p223:reactions", "Occurs": [ { "Max": 1 } ], "InitialVersion": "Microsoft365" }
              ]
            }
          }
          """;

    // As it is in the schema files
    const string placeholderParticle = $$"""{ "Kind": "Sequence", "Items": [ { "Name": "{{placeholderType}}", "Occurs": [ { "Max": 1 } ], "InitialVersion": "Microsoft365" } ] }""";

    const string placeholderChildren = $$"""[ { "Name": "{{placeholderType}}", "PropertyName": "PlaceholderTypeExtension" } ]""";

    // As it is in the schema files
    const string extensionParticle = """{ "Kind": "Sequence", "Items": [ { "Kind": "Any", "Occurs": [ { "Max": 1 } ] } ] }""";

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
            .IsEquivalentTo([filters, protectedRange, workbook, workbookExtension, pivotExtension, pivotTableExtension, extension, securityDescriptor], CollectionOrdering.Matching);

        var range = types[1];
        await Assert.That(Describe(range.Particle!)).IsEqualTo("Sequence 1..1 (x:securityDescriptor 0..0 Office2007)");
        await Assert.That(range.IsLeafElement).IsFalse();
        await Assert.That(range.BaseClass).IsEqualTo("OpenXmlCompositeElement");

        // Without a property, because there can be many, and the attribute has one with that name
        await Assert.That(range.Children.Select(_ => $"{_.PropertyName} {_.Name}"))
            .IsEquivalentTo([$" {securityDescriptor}"], CollectionOrdering.Matching);

        await Assert.That(types[7].BaseClass).IsEqualTo("OpenXmlLeafTextElement");
        await Assert.That(types[7].IsLeafText).IsTrue();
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
    public async Task ExtensionsOfWorkbooksHaveFeaturesAndLinks()
    {
        var type = ReadSpreadsheet(Type(filters, choice)).Types.Single(_ => _.Name.ToString() == workbookExtension);

        // Before the one that is any element
        await Assert.That(Describe(type.Particle!)).IsEqualTo(
            "Choice 1..1 (x14:slicerCaches 1..1 Office2010, xcalcf:calcFeatures 1..1 Office2019, xxlnp:externalLinksPr 1..1 Office2021, Any 1..1 ())");
        await Assert.That(type.Children.Select(_ => $"{_.PropertyName} {_.Name}"))
            .IsEquivalentTo([$"CalcFeatures {features}", $"ExternalLinksPr {links}"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ExtensionsOfPivotCachesHaveCleanDataSources()
    {
        var type = ReadSpreadsheet(Type(filters, choice)).Types.Single(_ => _.Name.ToString() == pivotExtension);

        await Assert.That(Describe(type.Particle!)).IsEqualTo(
            "Choice 1..1 (xlpar:autoRefresh 1..1 Microsoft365, xlpdsc:dataSourceClean 1..1 Microsoft365, Any 0..1 ())");
        await Assert.That(type.Children.Select(_ => $"{_.PropertyName} {_.Name}")).IsEquivalentTo([$"DataSourceClean {clean}"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task FailsWhenExtensionsOfPivotCachesWereCorrected()
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(
                spreadsheet,
                Type(filters, choice),
                protectedRangeLeaf,
                Type(workbook, workbookParticle, workbookChildren),
                Type(workbookExtension, workbookExtensionParticle),
                Type(pivotExtension, pivotExtensionParticle.Replace("xsd:boolean/xlpar:autoRefresh", clean))));

        await Assert.That(exception.Message).Contains(pivotExtension);
    }

    [Test]
    public async Task ExtensionsOfPivotTablesHaveFormatsAndDefaults()
    {
        var type = ReadSpreadsheet(Type(filters, choice)).Types.Single(_ => _.Name.ToString() == pivotTableExtension);

        await Assert.That(Describe(type.Particle!)).IsEqualTo(
            "Choice 1..1 (x15:pivotTableData 1..1 Office2013, x15:pivotTableServerFormats 1..1 Office2013, xpdl:pivotTableDefinition16 1..1 Office2019, Any 0..1 ())");
        await Assert.That(type.Children.Select(_ => $"{_.PropertyName} {_.Name}"))
            .IsEquivalentTo([$"PivotTableServerFormats {serverFormats}", $"PivotTableDefinition16 {pivotDefaults}"], CollectionOrdering.Matching);
    }

    [Test]
    [Arguments(pivotDefaults)]
    [Arguments(serverFormats)]
    public async Task FailsWhenExtensionsOfPivotTablesWereCorrected(string added)
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(
                spreadsheet,
                Type(filters, choice),
                protectedRangeLeaf,
                Type(workbook, workbookParticle, workbookChildren),
                Type(workbookExtension, workbookExtensionParticle),
                Type(pivotExtension, pivotExtensionParticle),
                Type(pivotTableExtension, pivotTableExtensionParticle.Replace("x15:CT_PivotTableData/x15:pivotTableData", added))));

        await Assert.That(exception.Message).Contains(pivotTableExtension);
    }

    /// <summary>
    /// The type had the child of the element that belongs in it, no uri, and only existed since Office 2019.
    /// </summary>
    [Test]
    public async Task ExtensionsOfChartsHaveTheElementAndAnyOther()
    {
        var types = ReadChart().Types;

        await Assert.That(types.Take(3).Select(_ => _.Name.ToString())).IsEquivalentTo([chartExtension, chartList, pieExtension], CollectionOrdering.Matching);
        await Assert.That(Describe(types[0].Particle!)).IsEqualTo("Choice 1..1 (c16r3:dataDisplayOptions16 1..1 Office2019, Any 0..1 ())");
        await Assert.That(types[0].Children.Select(_ => $"{_.PropertyName} {_.Name}")).IsEquivalentTo(
            ["DataDisplayOptions16 c16r3:CT_DataDisplayOptions16/c16r3:dataDisplayOptions16"]);
        await Assert.That(types[0].Attributes.Select(_ => _.QName.Name)).IsEquivalentTo(["uri"]);
        await Assert.That(types[0].Version).IsEqualTo(OfficeVersion.Office2007);
        await Assert.That(Describe(types[1].Particle!)).IsEqualTo("Sequence 1..1 (c:ext 0..0 Office2007)");
        await Assert.That(types[1].Children.Select(_ => _.Name.ToString())).IsEquivalentTo([chartExtension]);
    }

    [Test]
    public async Task FailsWhenExtensionsOfChartsWereCorrected()
    {
        var ofExtension = Assert.ThrowsExactly<InvalidOperationException>(() => ReadChart(extensionName: chartExtension));
        await Assert.That(ofExtension.Message).Contains(chartList);

        var ofList = Assert.ThrowsExactly<InvalidOperationException>(() => ReadChart(version: "Office2007"));
        await Assert.That(ofList.Message).Contains(chartList);
    }

    [Test]
    public async Task ValueOfBlankCellsHasNoPrefix()
    {
        var value = ReadBlank("c16r3:val").Types.Single().Attributes.Single();

        await Assert.That(value.QName.ToString()).IsEqualTo("val");
        await Assert.That($"{value.PropertyName} {value.Type} {value.Version} {value.Validators.Count}").IsEqualTo("Val BooleanValue Office2019 1");

        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => ReadBlank(":val"));
        await Assert.That(exception.Message).Contains(blank);

        static SchemaNamespace ReadBlank(string attribute) =>
            Read(
                "http://schemas.microsoft.com/office/drawing/2017/03/chart",
                $$"""
                  {
                    "Name": "{{blank}}",
                    "Summary": "",
                    "BaseClass": "OpenXmlLeafElement",
                    "IsLeafElement": true,
                    "Version": "Office2019",
                    "Attributes": [ { "QName": "{{attribute}}", "Type": "BooleanValue", "Version": "Office2019", "PropertyComments": "val", "Validators": [ { "Name": "OfficeVersionValidator" } ] } ]
                  }
                  """);
    }

    /// <summary>
    /// Office 2013 removed them from the series of five types of charts.
    /// </summary>
    [Test]
    [Arguments("c:ser")]
    [Arguments("c15:ser")]
    public async Task SeriesHaveNoOptionsForPictures(string element)
    {
        var types = (element == "c:ser" ? ReadChart() : Read(chart2012, [.. SeriesTypes(element), .. PivotTypes()]))
            .Types
            .Where(_ => _.Name.QName.Name == "ser")
            .ToList();

        await Assert.That(types.Select(_ => _.Name.Type.Name)).IsEquivalentTo(
            ["CT_LineSer", "CT_PieSer", "CT_RadarSer", "CT_BubbleSer", "CT_SurfaceSer"],
            CollectionOrdering.Matching);

        foreach (var type in types)
        {
            // Only the bubbles still have the second one
            var expected = type.Name.Type.Name == "CT_BubbleSer"
                ? "c:idx 1..1 Office2007, c:bubble3D 0..1 Office2007"
                : "c:idx 1..1 Office2007";

            await Assert.That(Describe(type.Particle!)).IsEqualTo($"Sequence 1..1 ({expected})");
            await Assert.That(type.Children.Count).IsEqualTo(type.Particle!.Items.Count);
        }
    }

    [Test]
    [Arguments("c:CT_LineSer/c15:ser", pictureOptions)]
    [Arguments("c:CT_BubbleSer/c15:ser", pictureOptions)]
    [Arguments("c:CT_SurfaceSer/c15:ser", bubbles)]
    public async Task FailsWhenSeriesWereCorrected(string name, string removed)
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(chart2012, [.. SeriesTypes("c15:ser", name, removed), .. PivotTypes()]));

        await Assert.That(exception.Message).Contains(name);
    }

    /// <summary>
    /// The options follow the source, and Excel doesn't read the source when its children are in c:.
    /// </summary>
    [Test]
    public async Task ChartsHaveTheSourceAndTheOptionsOfPivotCharts()
    {
        var extension = ReadChart().Types.Single(_ => _.Name.ToString() == chartSpaceExtension);
        var group = extension.Particle!.Items[1];

        await Assert.That(Describe(extension.Particle)).IsEqualTo(
            "Choice 1..1 (c14:sketchOptions 1..1 Office2010, Group 1..1 (Sequence 1..1 (c15:pivotSource 1..1 Office2013, c15:pivotOptions 0..1 Office2013)), Any 0..0 ())");
        await Assert.That(group.InitialVersion).IsEqualTo(OfficeVersion.Office2013);
        await Assert.That(extension.Children.Select(_ => $"{_.PropertyName} {_.Name}")).IsEquivalentTo(
            ["SketchOptions c14:CT_SketchOptions/c14:sketchOptions", $"PivotSource {pivotSource}", $"PivotOptions2013 {pivotOptions}"],
            CollectionOrdering.Matching);

        var types = Read(chart2012, [.. SeriesTypes("c15:ser"), .. PivotTypes()]).Types;
        var source = types.Single(_ => _.Name.ToString() == pivotSource);

        await Assert.That(Describe(source.Particle!)).IsEqualTo("Sequence 1..1 (c15:name 1..1 Office2013, c15:fmtId 1..1 Office2013, c:extLst 0..1 Office2007)");
        await Assert.That(source.Children.Select(_ => $"{_.PropertyName} {_.Name}")).IsEquivalentTo(
            ["PivotTableName c:ST_Xstring/c15:name", "FormatId c:CT_UnsignedInt/c15:fmtId", "ExtensionList c:CT_ExtensionList/c:extLst"],
            CollectionOrdering.Matching);

        var options = types.Single(_ => _.Name.ToString() == pivotOptions);

        await Assert.That(Describe(options.Particle!)).IsEqualTo(
            "Sequence 1..1 (c15:dropZoneFilter 0..1 Office2013, c15:dropZoneCategories 0..1 Office2013, c15:dropZoneData 0..1 Office2013, c15:dropZoneSeries 0..1 Office2013, c15:dropZonesVisible 0..1 Office2013)");

        // Every child of the new types has a type in the same namespace
        await Assert.That(options.Children.Concat(source.Children.Take(2)).Select(_ => _.Name.ToString()).Except(types.Select(_ => _.Name.ToString()))).IsEmpty();
    }

    [Test]
    public async Task NumberFormatsOfPivotChartsHaveAPrefix()
    {
        var type = Read(chart2012, [.. SeriesTypes("c15:ser"), .. PivotTypes()])
            .Types
            .Single(_ => _.Name.ToString() == numberFormat);

        await Assert.That(type.Attributes.Select(_ => $"{_.QName} {_.PropertyName} {_.Type} {_.PropertyComments} {_.Validators.Count}")).IsEquivalentTo(
            ["c:formatCode FormatCode StringValue Code 1", "c:sourceLinked SourceLinked BooleanValue Linked 0"],
            CollectionOrdering.Matching);
    }

    /// <summary>
    /// The children of the source are in c15:, an attribute has a prefix, or the options are there.
    /// </summary>
    [Test]
    [Arguments("/c:name", "/c15:name", pivotSource)]
    [Arguments("/c:fmtId", "/c15:fmtId", pivotSource)]
    [Arguments(":formatCode", "c:formatCode", numberFormat)]
    [Arguments(pivotSource, pivotOptions, pivotOptions)]
    public async Task FailsWhenPivotChartsWereCorrected(string from, string to, string expected)
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(chart2012, [.. SeriesTypes("c15:ser"), .. PivotTypes().Select(_ => _.Replace(from, to))]));

        await Assert.That(exception.Message).Contains(expected);
    }

    [Test]
    public async Task FailsWhenTheOptionsOfPivotChartsWereAdded()
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(
            () => ReadChart(chartSpace: chartSpaceParticle.Replace(pivotSource, pivotOptions)));

        await Assert.That(exception.Message).Contains(chartSpaceExtension);
    }

    [Test]
    public async Task WorkbooksHavePivotTables()
    {
        var part = ReadPart("WorkbookPart", "WorksheetPart");

        await Assert.That(part.Children.Select(_ => $"{_.Name} {_.ApiName} {_.MaxOccursGreatThanOne} {_.MinOccursIsNonZero}"))
            .IsEquivalentTo(["WorksheetPart Parts False False", "PivotTablePart PivotTableParts True False"], CollectionOrdering.Matching);

        await Assert.That(ReadPart("WorksheetPart", "PivotTablePart").Children.Count).IsEqualTo(1);

        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => ReadPart("WorkbookPart", "PivotTablePart"));

        await Assert.That(exception.Message).Contains("WorkbookPart");
    }

    static Part ReadPart(string name, string child)
    {
        var json = $$"""{ "Name": "{{name}}", "Base": "OpenXmlPart", "RelationshipType": "type", "Paths": { "General": "path" }, "Children": [ { "Name": "{{child}}", "ApiName": "Parts" } ] }""";

        return OpenXmlGeneratorDataSource.Deserialize<Part>(json.ToCharArray())!;
    }

    // As they are in the schema files, without the validators of the text
    static string[] PivotTypes() =>
    [
        Type(
            pivotSource,
            """{ "Kind": "Sequence", "Items": [ { "Name": "c:ST_Xstring/c:name" }, { "Name": "c:CT_UnsignedInt/c:fmtId" }, { "Name": "c:CT_ExtensionList/c:extLst", "Occurs": [ { "Max": 1 } ] } ] }""",
            """[ { "Name": "c:ST_Xstring/c:name", "PropertyName": "PivotTableName" }, { "Name": "c:CT_UnsignedInt/c:fmtId", "PropertyName": "FormatId" }, { "Name": "c:CT_ExtensionList/c:extLst", "PropertyName": "ExtensionList" } ]"""),
        $$"""
          {
            "Name": "{{numberFormat}}",
            "Summary": "",
            "BaseClass": "OpenXmlLeafElement",
            "Attributes": [
              { "QName": ":formatCode", "PropertyName": "FormatCode", "Type": "StringValue", "PropertyComments": "Code", "Validators": [ { "Name": "RequiredValidator" } ] },
              { "QName": ":sourceLinked", "PropertyName": "SourceLinked", "Type": "BooleanValue", "PropertyComments": "Linked" }
            ]
          }
          """,
    ];

    /// <summary>
    /// As in the schema files, with fewer elements. The given type doesn't have one of its elements.
    /// </summary>
    static IEnumerable<string> SeriesTypes(string element, string? corrected = null, string? removed = null)
    {
        foreach (var type in (string[]) ["CT_LineSer", "CT_PieSer", "CT_RadarSer", "CT_BubbleSer", "CT_SurfaceSer"])
        {
            var name = $"c:{type}/{element}";
            var children = new List<string> {"c:CT_UnsignedInt/c:idx", pictureOptions};

            if (type is "CT_BubbleSer" or "CT_SurfaceSer")
            {
                children.Add(bubbles);
            }

            if (name == corrected)
            {
                children.Remove(removed!);
            }

            var elements = children.Select(_ => $$"""{ "Name": "{{_}}" }""").ToList();
            var optional = children.Skip(1).Select(_ => $$"""{ "Name": "{{_}}", "Occurs": [ { "Max": 1 } ] }""");
            var items = string.Join(", ", [elements[0], .. optional]);

            yield return Type(
                name,
                $$"""{ "Kind": "Sequence", "Items": [ {{items}} ] }""",
                $"[ {string.Join(", ", elements)} ]");
        }
    }

    // As they are in the schema files, without the validators
    static SchemaNamespace ReadChart(string extensionName = wrongChartExtension, string version = "Office2019", string chartSpace = chartSpaceParticle) =>
        Read(
            chartNamespace,
            [
                $$"""
                  {
                    "Name": "{{extensionName}}",
                    "Summary": "",
                    "BaseClass": "OpenXmlCompositeElement",
                    "Version": "Office2019",
                    "Children": [ { "Name": "c16r3:CT_BooleanFalse/c16r3:dispNaAsBlank", "PropertyName": "BooleanFalse" } ],
                    "Particle": { "Kind": "Sequence", "Items": [ { "Name": "c16r3:CT_BooleanFalse/c16r3:dispNaAsBlank", "Occurs": [ { "Max": 1 } ], "InitialVersion": "Office2019" } ] }
                  }
                  """,
                ListOf(chartList, extensionName, version),
                $$"""
                  {
                    "Name": "{{pieExtension}}",
                    "Summary": "",
                    "BaseClass": "OpenXmlCompositeElement",
                    "Attributes": [ { "QName": ":uri", "Type": "StringValue", "PropertyComments": "URI" } ],
                    "Children": [ { "Name": "c15:CT_FilteredPieSer/c15:filteredPieSeries", "PropertyName": "FilteredPieSeries" } ],
                    "Particle": { "Kind": "Choice", "Items": [ { "Name": "c15:CT_FilteredPieSer/c15:filteredPieSeries", "InitialVersion": "Office2013" }, { "Kind": "Any", "Occurs": [ { "Max": 1 } ] } ] }
                  }
                  """,
                Type(
                    chartSpaceExtension,
                    chartSpace,
                    $$"""[ { "Name": "c14:CT_SketchOptions/c14:sketchOptions", "PropertyName": "SketchOptions" }, { "Name": "{{pivotSource}}", "PropertyName": "PivotSource" } ]"""),
                .. SeriesTypes("c:ser"),
            ]);

    const string chartSpaceParticle =
        $$"""
          { "Kind": "Choice", "Items": [
            { "Name": "c14:CT_SketchOptions/c14:sketchOptions", "InitialVersion": "Office2010" },
            { "Name": "{{pivotSource}}", "InitialVersion": "Office2013" },
            { "Kind": "Any", "Occurs": [ { "Max": 1 } ] } ] }
          """;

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

        foreach (var added in new[] {features, links})
        {
            var ofExtension = Assert.ThrowsExactly<InvalidOperationException>(
                () => Read(
                    spreadsheet,
                    Type(filters, choice),
                    protectedRangeLeaf,
                    Type(workbook, workbookParticle, workbookChildren),
                    Type(workbookExtension, workbookExtensionParticle.Replace("x14:CT_SlicerCaches/x14:slicerCaches", added))));
            await Assert.That(ofExtension.Message).Contains(workbookExtension);
        }
    }

    [Test]
    public async Task ExtensionsHaveRichFiltersArraysIconsAndGroupings()
    {
        var type = ReadSpreadsheet(Type(filters, choice)).Types.Single(_ => _.Name.ToString() == extension);

        await Assert.That(type.KnownChildren.Select(_ => _.ToString())).IsEquivalentTo([timeGroupings, dynamicArray, richFilter, richSort, icons, iconsOfView], CollectionOrdering.Matching);
        await Assert.That(type.Children.Select(_ => $"{_.PropertyName} {_.Name}"))
            .IsEquivalentTo([$" {richFilter}", $" {richSort}", $" {dynamicArray}", $" {icons}", $" {iconsOfView}", $" {timeGroupings}"], CollectionOrdering.Matching);
        await Assert.That(Describe(type.Particle!)).IsEqualTo("Sequence 1..1 (Any 0..1 ())");
    }

    [Test]
    public async Task FailsWhenExtensionsWereCorrected()
    {
        const string corrected = $$"""{ "Kind": "Choice", "Items": [ { "Name": "{{richFilter}}" }, { "Kind": "Any", "Occurs": [ { "Max": 1 } ] } ] }""";

        var exception = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(
                spreadsheet,
                Type(filters, choice),
                protectedRangeLeaf,
                Type(workbook, workbookParticle, workbookChildren),
                Type(workbookExtension, workbookExtensionParticle),
                Type(pivotExtension, pivotExtensionParticle),
                Type(pivotTableExtension, pivotTableExtensionParticle),
                Type(extension, corrected)));

        await Assert.That(exception.Message).Contains(extension);
    }

    [Test]
    public async Task GraphicsHaveChartsModelsAndZooms()
    {
        var type = ReadDrawing(graphicElements).Types.Single(_ => _.Name.ToString() == graphicData);

        await Assert.That(type.AdditionalElements.Select(_ => _.ToString())).IsEquivalentTo(
            [
                "c:CT_RelId/c:chart",
                "dgm:CT_RelIds/dgm:relIds",
                chart,
                model3D,
                sectionZoom,
                slideZoom,
                summaryZoom,
            ],
            CollectionOrdering.Matching);
        await Assert.That(type.Children.Select(_ => $"{_.PropertyName} {_.Name}"))
            .IsEquivalentTo([$" {chart}", $" {model3D}", $" {sectionZoom}", $" {slideZoom}", $" {summaryZoom}"], CollectionOrdering.Matching);
        await Assert.That(Describe(type.Particle!)).IsEqualTo("Sequence 1..1 (Any 0..0 ())");
    }

    [Test]
    [Arguments("[]")]
    [Arguments($"""[ "{chart}" ]""")]
    [Arguments($"""[ "{model3D}" ]""")]
    [Arguments($"""[ "{slideZoom}" ]""")]
    public async Task FailsWhenGraphicsWereCorrected(string elements)
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => ReadDrawing(elements));

        await Assert.That(exception.Message).Contains(graphicData);
    }

    [Test]
    public async Task ExtensionsOfDrawingsHaveShapesOfLayoutsAndIdsOfTables()
    {
        var type = ReadDrawing(graphicElements).Types.Single(_ => _.Name.ToString() == drawingExtension);

        await Assert.That(type.KnownChildren.Select(_ => _.ToString())).IsEquivalentTo([layoutShape, rowId, columnId], CollectionOrdering.Matching);
        await Assert.That(type.Children.Select(_ => $"{_.PropertyName} {_.Name}")).IsEquivalentTo([$" {layoutShape}", $" {rowId}", $" {columnId}"], CollectionOrdering.Matching);
        await Assert.That(Describe(type.Particle!)).IsEqualTo("Sequence 1..1 (Any 0..1 ())");
    }

    [Test]
    public async Task FailsWhenExtensionsOfDrawingsWereCorrected()
    {
        const string corrected = $$"""{ "Kind": "Choice", "Items": [ { "Name": "{{layoutShape}}" }, { "Kind": "Any", "Occurs": [ { "Max": 1 } ] } ] }""";

        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => ReadDrawing(graphicElements, corrected));

        await Assert.That(exception.Message).Contains(drawingExtension);
    }

    [Test]
    [Arguments(defaultRun)]
    [Arguments(styleRun)]
    [Arguments(listRun)]
    public async Task RunPropertiesHaveWhatARunHas(string name)
    {
        var type = ReadRunProperties().Types.Single(_ => _.Name.ToString() == name);

        await Assert.That(Describe(type.Particle!)).IsEqualTo(
            "Sequence 1..1 (Group 1..1 (Sequence 1..1 (" +
            "Group 0..1 (Sequence 1..1 (w:b 0..1 Office2007, w:szCs 0..1 Office2007)), " +
            "Group 0..1 (Sequence 1..1 (w:highlight 0..1 Office2007)), " +
            "Group 0..1 (Sequence 1..1 (w:u 0..1 Office2007, w:vertAlign 0..1 Office2007)), " +
            "Group 0..1 (Sequence 1..1 (w:rtl 0..1 Office2007, w:cs 0..1 Office2007)), " +
            "Group 0..1 (Sequence 1..1 (w:em 0..1 Office2007, w:specVanish 0..1 Office2007)), " +
            "Group 1..1 (Sequence 1..1 (w14:glow 0..1 Office2010, w14:shadow 0..1 Office2010, w14:reflection 0..1 Office2010, " +
            "w14:textOutline 0..1 Office2010, w14:textFill 0..1 Office2010, w14:scene3d 0..1 Office2010, w14:props3d 0..1 Office2010)), " +
            "Group 1..1 (Sequence 1..1 (w14:ligatures 0..1 Office2010, w14:numForm 0..1 Office2010, w14:numSpacing 0..1 Office2010, " +
            "w14:stylisticSets 0..1 Office2010, w14:cntxtAlts 0..1 Office2010)))), " +
            "Group 0..1 (Sequence 1..1 (w:rPrChange 0..1 Office2007)))");

        await Assert.That(type.Children.Select(_ => _.PropertyName!)).IsEquivalentTo(
            [
                "Bold",
                "FontSizeComplexScript",
                "Highlight",
                "Underline",
                "VerticalTextAlignment",
                "RightToLeftText",
                "ComplexScript",
                "Emphasis",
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
        (string From, string To)[] changes =
        [
            ("w:CT_OnOff/w:b", "w14:CT_Ligatures/w14:ligatures"),
            ("w:CT_OnOff/w:b", "w:CT_Highlight/w:highlight"),
            ("w:CT_HpsMeasure/w:szCs", "w:CT_HpsMeasure/w:sz"),
            ("w:CT_OnOff/w:specVanish", "w:CT_OnOff/w:oMath"),
        ];

        foreach (var (from, to) in changes)
        {
            var exception = Assert.ThrowsExactly<InvalidOperationException>(() => ReadRunProperties(name, _ => _.Replace(from, to)));

            await Assert.That(exception.Message).Contains(name);
        }
    }

    /// <summary>
    /// The data has these two for the number of a list, so they are only added to the others.
    /// </summary>
    [Test]
    [Arguments(defaultRun)]
    [Arguments(styleRun)]
    public async Task FailsWhenTheDirectionWasCorrected(string name)
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(
            () => ReadRunProperties(name, _ => _.Replace("w:CT_OnOff/w:b", "w:CT_OnOff/w:rtl")));

        await Assert.That(exception.Message).Contains(name);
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

    [Test]
    [Arguments(word, levelAlignment, "left, center, right, start Office2010 Start, end Office2010 End")]
    [Arguments(word, tableAlignment, "left, center, right, start Office2010 Start, end Office2010 End")]
    [Arguments(drawingMain, textAnchor, "t, ctr, b, just Office2007 Justified, dist Office2007 Distributed")]
    [Arguments(word, cellAlignment, "top, center, bottom, both Office2007 Both")]
    [Arguments(word, footnotePosition, "pageBottom, beneathText, sectEnd, docEnd Office2007 DocumentEnd")]
    [Arguments(word, captionPosition, "above, below, left Office2007 Left, right Office2007 Right")]
    [Arguments(spreadsheet, formatAction, "blank, formatting, drill Office2007 Drill, formula Office2007 Formula")]
    [Arguments(presentation, masterRelation, "sameClick, nextClick, lastClick Office2007 LastClick")]
    public async Task EnumsHaveTheirMissingValues(string targetNamespace, string name, string expected)
    {
        var schema = targetNamespace switch
        {
            word => ReadRunProperties(),
            spreadsheet => ReadSpreadsheet(Type(filters, choice)),
            presentation => ReadPresentation(),
            _ => ReadDrawing(graphicElements),
        };
        var facets = schema.Enums.Single(_ => _.Type.ToString() == name).Facets;
        var original = expected.Split([", "], StringSplitOptions.None).Count(_ => !_.Contains(' '));
        var values = facets.Select((facet, index) => index < original ? facet.Value : $"{facet.Value} {facet.Version} {facet.Name}");

        await Assert.That(string.Join(", ", values)).IsEqualTo(expected);
    }

    [Test]
    [Arguments(word, levelAlignment, "left", "start")]
    [Arguments(word, tableAlignment, "right", "end")]
    [Arguments(drawingMain, textAnchor, "b", "dist")]
    [Arguments(word, cellAlignment, "bottom", "both")]
    [Arguments(word, footnotePosition, "sectEnd", "docEnd")]
    [Arguments(word, captionPosition, "below", "left")]
    [Arguments(spreadsheet, formatAction, "formatting", "drill")]
    [Arguments(presentation, masterRelation, "nextClick", "lastClick")]
    public async Task FailsWhenAnEnumWasCorrected(string targetNamespace, string name, string value, string added)
    {
        var enums = EnumsOf(targetNamespace);
        string[] changed =
        [
            // The value was added
            Change(_ => _.Replace($$"""{ "Value": "{{value}}" }""", $$"""{ "Value": "{{value}}" }, { "Value": "{{added}}" }""")),

            // The enum is gone
            Change(_ => _.Replace(name, "x:ST_Other")),
        ];

        foreach (var json in changed)
        {
            var exception = Assert.ThrowsExactly<InvalidOperationException>(() => ReadWithEnums(targetNamespace, json));

            await Assert.That(exception.Message).Contains(name);
        }

        string Change(Func<string, string> change) =>
            string.Join(", ", enums.Select(_ => _.Contains(name) ? change(_) : _));
    }

    /// <summary>
    /// The attribute of w:defaultTabStop is in its base type. The other element with that type has a number of pages.
    /// </summary>
    [Test]
    public async Task LengthsAreMarked()
    {
        var marked = ReadRunProperties().Types
            .Where(_ => _.Lengths.Count > 0)
            .Select(_ => $"{_.Name}: {string.Join(", ", _.Lengths)}");

        await Assert.That(marked).IsEquivalentTo(
            lengths.Select(_ => $"{_.Name}: {string.Join(", ", _.Attributes)}"),
            CollectionOrdering.Matching);
    }

    [Test]
    [Arguments("w:CT_TabStop/w:tab", "CT_TabStop")]
    [Arguments("w:CT_TabStop/w:tab", "w:pos")]
    [Arguments("w:CT_TabStop/w:tab", "Int32Value")]
    [Arguments(nonNegativeShort, "CT_NonNegativeShort")]
    [Arguments(nonNegativeShort, "Int16Value")]
    public async Task FailsWhenALengthWasCorrected(string name, string renamed)
    {
        string[] types = [.. LengthTypes().Select(_ => _.Contains($"\"{name}\"") ? _.Replace(renamed, $"{renamed}2") : _)];

        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => Read(word, [.. types, .. SmartTagTypes()]));

        // The base type is only looked for when the type itself has no attributes
        await Assert.That(exception.Message).Contains(name.TrimEnd('/'));
    }

    /// <summary>
    /// In the standard, a smart tag comes right before the content control. It has the same content as w:customXml.
    /// </summary>
    [Test]
    public async Task RunsCanBeInSmartTags()
    {
        var types = ReadRunProperties().Types;
        var custom = types.Single(_ => _.Name.ToString() == customXml);
        var tag = types.Single(_ => _.Name.ToString() == smartTag);

        const string content = "Group 0..0 (Choice 1..1 (w:hyperlink 1..1 Office2007, w:smartTag 1..1 Office2007, w:sdt 1..1 Office2007, w:r 0..0 Office2007))";
        await Assert.That(Describe(custom.Particle!)).IsEqualTo($"Sequence 1..1 (w:customXmlPr 0..1 Office2007, {content})");
        await Assert.That(Describe(tag.Particle!)).IsEqualTo($"Sequence 1..1 (w:smartTagPr 0..1 Office2007, {content})");

        await Assert.That(custom.Children.Select(_ => _.Name.QName.Name)).IsEquivalentTo(
            ["hyperlink", "smartTag", "sdt", "r"],
            CollectionOrdering.Matching);
        await Assert.That(tag.Children.Select(_ => $"{_.Name.QName.Name} {_.PropertyName}")).IsEquivalentTo(
            ["smartTagPr SmartTagProperties", "hyperlink ", "smartTag ", "sdt ", "r "],
            CollectionOrdering.Matching);
    }

    /// <summary>
    /// Equations are in another file, which doesn't get the types.
    /// </summary>
    [Test]
    public async Task EquationsCanHaveSmartTags()
    {
        const string oMath = "m:CT_OMath/m:oMath";
        const string content = """{ "Kind": "Choice", "Items": [ { "Name": "w:CT_SdtRun/w:sdt" } ] }""";

        var types = Read(officeMath, Type(run, runParticle), Type(control, controlParticle), Type(oMath, content)).Types;

        await Assert.That(Describe(types[2].Particle!)).IsEqualTo("Choice 1..1 (w:smartTag 1..1 Office2007, w:sdt 1..1 Office2007)");
        await Assert.That(types.Count).IsEqualTo(3);
    }

    /// <summary>
    /// The abstract type of w:ins and w:del has no particle.
    /// </summary>
    [Test]
    public async Task AbstractTypesHaveSmartTagsInTheirLists()
    {
        const string json =
            """
            {
              "Name": "w:CT_RunTrackChange/",
              "Summary": "",
              "BaseClass": "",
              "IsAbstract": true,
              "AdditionalElements": [ "w:CT_R/w:r", "w:CT_SdtRun/w:sdt" ],
              "Children": [ { "Name": "w:CT_SdtRun/w:sdt" }, { "Name": "w:CT_R/w:r" } ]
            }
            """;

        var type = Read(word, [json, .. RunTypes(), .. ParagraphTypes(), widths, .. LengthTypes(), .. SmartTagTypes()]).Types[0];

        await Assert.That(type.KnownChildren.Select(_ => _.ToString())).IsEquivalentTo(
            ["w:CT_R/w:r", "w:CT_SdtRun/w:sdt", smartTag],
            CollectionOrdering.Matching);
        await Assert.That(type.Children.Select(_ => _.Name.ToString())).IsEquivalentTo(
            [smartTag, "w:CT_SdtRun/w:sdt", "w:CT_R/w:r"],
            CollectionOrdering.Matching);
    }

    [Test]
    public async Task SettingsHaveThoseOfSmartTags()
    {
        var types = ReadRunProperties().Types;

        await Assert.That(types.Where(_ => _.Name.ToString() is settings or webSettings).Select(_ => Describe(_.Particle!))).IsEquivalentTo(
            [
                "Sequence 1..1 (w:readModeInkLockDown 0..1 Office2007, w:smartTagType 0..0 Office2007, w:shapeDefaults 0..1 Office2007, w:doNotEmbedSmartTags 0..1 Office2007, w:decimalSymbol 0..1 Office2007)",
                "Sequence 1..1 (w:targetScreenSz 0..1 Office2007, w:saveSmartTagsAsXml 0..1 Office2007)",
            ],
            CollectionOrdering.Matching);
        await Assert.That(types.Where(_ => _.Name.ToString() is settings or webSettings).SelectMany(_ => _.Children).Select(_ => $"{_.Name.QName.Name} {_.PropertyName}")).IsEquivalentTo(
            [
                "readModeInkLockDown ",
                "smartTagType ",
                "shapeDefaults ",
                "doNotEmbedSmartTags ",
                "decimalSymbol ",
                "targetScreenSz TargetScreenSize",
                "saveSmartTagsAsXml SaveSmartTagsAsXml",
            ],
            CollectionOrdering.Matching);
    }

    [Test]
    [Arguments(settings, "readModeInkLockDown")]
    [Arguments(settings, "shapeDefaults")]
    [Arguments(webSettings, "targetScreenSz")]
    [Arguments(customXml, "customXmlPr")]
    public async Task FailsWhenWhatIsNextToSmartTagsWasCorrected(string name, string next)
    {
        var types = SmartTagTypes().Select(_ => _.Contains($"\"{name}\"") ? _.Replace($"w:{next}\"", $"w:{next}2\"") : _);

        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => Read(word, [.. types, .. LengthTypes()]));

        await Assert.That(exception.Message).Contains(name);
    }

    /// <summary>
    /// Its type is in data-additions/.
    /// </summary>
    [Test]
    public async Task TransitionsHaveMorph()
    {
        var type = ReadPresentation().Types.Single(_ => _.Name.ToString() == transition);

        await Assert.That(Describe(type.Particle!)).IsEqualTo(
            "Sequence 1..1 (Choice 0..1 (p:zoom 1..1 Office2007, p15:prstTrans 1..1 Office2013, p159:morph 1..1 Office2019), p:sndAc 0..1 Office2007)");
        await Assert.That(type.Children.Select(_ => _.Name.QName.ToString())).IsEquivalentTo(
            ["p:zoom", "p15:prstTrans", "p159:morph", "p:sndAc"],
            CollectionOrdering.Matching);
    }

    [Test]
    public async Task FailsWhenTransitionsWereCorrected()
    {
        var corrected = transitionParticle.Replace("\"Office2013\" }", $"\"Office2013\" }}, {{ \"Name\": \"{morph}\" }}");

        var exception = Assert.ThrowsExactly<InvalidOperationException>(
            () => ReadPresentation(transitions: corrected));

        await Assert.That(exception.Message).Contains(transition);
    }

    [Test]
    public async Task ShapesOfPresentationsHaveNarrationsAndMarksOfTheDesigner()
    {
        var extension = ReadPresentation().Types.Single(_ => _.Name.ToString() == shapeExtension);

        await Assert.That(Describe(extension.Particle!)).IsEqualTo(
            "Choice 1..1 (p14:media 1..1 Office2010, p15:isNarration 1..1 Office2013, p16:designElem 1..1 Office2016, p184:classification 1..1 Office2019, p202:designPr 1..1 Office2021, Any 0..1 ())");
        await Assert.That(extension.Children.Select(_ => $"{_.PropertyName} {_.Name}")).IsEquivalentTo(
            [$"IsNarration {isNarration}", $"DesignElement {designElement}", $"ClassificationOutcome {classification}", $"DesignerDrawingProps {designer}"],
            CollectionOrdering.Matching);

        var type = Read(presentation2013, Type("p15:CT_PresetTransition/p15:prstTrans", choice)).Types[1];

        await Assert.That($"{type.Name} {type.BaseClass} {type.Version} {type.IsLeafElement}").IsEqualTo($"{isNarration} OpenXmlLeafElement Office2013 True");
        await Assert.That(type.Attributes.Select(_ => $"{_.QName} {_.PropertyName} {_.Type}")).IsEquivalentTo(["val Val BooleanValue"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task FailsWhenNarrationsWereAdded()
    {
        var ofExtension = Assert.ThrowsExactly<InvalidOperationException>(
            () => ReadPresentation(shapes: shapeExtensionParticle.Replace("p14:CT_Media/p14:media", isNarration)));
        await Assert.That(ofExtension.Message).Contains(shapeExtension);

        var ofType = Assert.ThrowsExactly<InvalidOperationException>(() => Read(presentation2013, Type(isNarration, choice)));
        await Assert.That(ofType.Message).Contains(isNarration);
    }

    [Test]
    [Arguments(designElement)]
    [Arguments(classification)]
    [Arguments(designer)]
    public async Task FailsWhenExtensionsOfShapesWereCorrected(string added)
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(
            () => ReadPresentation(shapes: shapeExtensionParticle.Replace("p14:CT_Media/p14:media", added)));

        await Assert.That(exception.Message).Contains(shapeExtension);
    }

    [Test]
    public async Task PropertiesOfPresentationsCanRecommendReadOnly()
    {
        var extension = ReadPresentation().Types.Single(_ => _.Name.ToString() == propertiesExtension);

        await Assert.That(Describe(extension.Particle!)).IsEqualTo(
            "Choice 1..1 (p15:chartTrackingRefBased 1..1 Office2010, p1710:readonlyRecommended 1..1 Office2019, Any 0..1 ())");
        await Assert.That(extension.Children.Select(_ => $"{_.PropertyName} {_.Name}")).IsEquivalentTo([$"ReadonlyRecommended {readOnly}"]);

        var exception = Assert.ThrowsExactly<InvalidOperationException>(
            () => ReadPresentation(properties: propertiesExtensionParticle.Replace("p15:CT_ChartTrackingRefBased/p15:chartTrackingRefBased", readOnly)));

        await Assert.That(exception.Message).Contains(propertiesExtension);
    }

    [Test]
    public async Task ExtensionsOfPresentationsHaveTheTypeOfPlaceholdersAndCaptions()
    {
        var types = ReadPresentation().Types;
        var type = types.Single(_ => _.Name.ToString() == presentationExtension);

        await Assert.That(type.KnownChildren.Select(_ => _.ToString())).IsEquivalentTo([tracks, placeholderType], CollectionOrdering.Matching);
        await Assert.That(type.Children.Select(_ => $"{_.PropertyName} {_.Name}")).IsEquivalentTo([$" {placeholderType}", $" {tracks}"], CollectionOrdering.Matching);
        await Assert.That(Describe(type.Particle!)).IsEqualTo("Sequence 1..1 (Any 0..1 ())");

        // Nothing had this type
        await Assert.That(types.Select(_ => _.Name.ToString())).DoesNotContain(placeholderExtension);
        await Assert.That(ReadClasses((presentationExtension, "Extension"), (placeholderExtension, "PlaceholderExtension"))).IsEquivalentTo([$"{presentationExtension} Extension"]);
    }

    [Test]
    public async Task FailsWhenTheExtensionOfPlaceholdersWasCorrected()
    {
        string[] others =
        [
            Type(transition, transitionParticle, transitionChildren),
            Type(shapeExtension, shapeExtensionParticle),
            Type(propertiesExtension, propertiesExtensionParticle),
            commentExtensionLeaf,
            Type(presentationExtension, extensionParticle),
        ];
        var type = Type(placeholderExtension, placeholderParticle, placeholderChildren);

        string[][] corrected =
        [
            // It is gone, has another element, a uri, or a parent
            [],
            [type.Replace(placeholderType, "p232:CT_Other/p232:other")],
            [type.Replace("\"BaseClass\": \"\"", "\"BaseClass\": \"\", \"Attributes\": [ { \"QName\": \":uri\", \"Type\": \"StringValue\", \"PropertyComments\": \"\" } ]")],
            [type, ListOf("p:CT_PlaceholderExtensionList/p:extLst", placeholderExtension)],
        ];

        foreach (var types in corrected)
        {
            var exception = Assert.ThrowsExactly<InvalidOperationException>(() => Read(presentation, [.. others, .. types]));

            await Assert.That(exception.Message).Contains(placeholderExtension);
        }
    }

    [Test]
    public async Task ExtensionsOfCommentsHaveAUriAndAnyElement()
    {
        var type = ReadPresentation().Types.Single(_ => _.Name.ToString() == commentExtension);

        await Assert.That(Describe(type.Particle!)).IsEqualTo(
            "Choice 1..1 (p228:taskDetails 1..1 Microsoft365, p223:reactions 1..1 Microsoft365, Any 0..1 ())");
        await Assert.That(type.CompositeType).IsEqualTo(ParticleOrderType.OneChoice);
        await Assert.That(type.Children.Select(_ => _.PropertyName!)).IsEquivalentTo(["TaskDetails", "Reactions"], CollectionOrdering.Matching);
        await Assert.That(type.Attributes.Select(_ => $"{_.QName} {_.PropertyName} {_.Type} {string.Join(", ", _.Validators.Select(validator => validator.Name))}")).IsEquivalentTo(
            ["uri Uri StringValue RequiredValidator, StringValidator"]);
    }

    [Test]
    [Arguments("\"BaseClass\": \"\"", "\"BaseClass\": \"\", \"Attributes\": [ { \"QName\": \":uri\", \"Type\": \"StringValue\", \"PropertyComments\": \"\" } ]")]
    [Arguments("\"Kind\": \"Sequence\"", "\"Kind\": \"Choice\"")]
    public async Task FailsWhenExtensionsOfCommentsWereCorrected(string from, string to)
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => ReadPresentation(comments: commentExtensionLeaf.Replace(from, to)));

        await Assert.That(exception.Message).Contains(commentExtension);
    }

    [Test]
    [Arguments(paragraph, "w:outlineLvl, w:divId, w15:collapsed, w:cnfStyle, w:rPr")]
    [Arguments(earlierParagraph, "w:outlineLvl, w:divId, w15:collapsed, w:cnfStyle")]
    [Arguments(styleParagraph, "w:outlineLvl, w15:collapsed, w:pPrChange")]
    [Arguments(listParagraph, "w:outlineLvl, w15:collapsed")]
    [Arguments(defaultParagraph, "w:outlineLvl, w15:collapsed")]
    public async Task ParagraphPropertiesCanBeCollapsed(string name, string order)
    {
        var type = ReadRunProperties().Types.Single(_ => _.Name.ToString() == name);

        await Assert.That(string.Join(", ", type.Children.Select(_ => _.Name!.QName))).IsEqualTo(order);
        await Assert.That(string.Join(", ", type.Elements.Select(_ => _.Name!.QName))).IsEqualTo(order);
        await Assert.That(type.Children.Single(_ => _.Name!.ToString() == collapsed).PropertyName).IsEqualTo("DefaultCollapsed");
        await Assert.That(Describe(type.Particle!)).Contains("w15:collapsed 0..1 Office2013");
    }

    [Test]
    [Arguments(paragraph, "w:CT_Cnf/w:cnfStyle", collapsed)]
    [Arguments(styleParagraph, "w:CT_PPrChange/w:pPrChange", collapsed)]
    [Arguments(listParagraph, "w:CT_DecimalNumber/w:outlineLvl", collapsed)]
    [Arguments(defaultParagraph, "w:CT_DecimalNumber/w:outlineLvl", "w:CT_DecimalNumber/w:other")]
    [Arguments(earlierParagraph, "CT_PPrExtended", "CT_PPrOther")]
    public async Task FailsWhenParagraphPropertiesWereCorrected(string name, string from, string to)
    {
        string[] types = [.. ParagraphTypes().Select(_ => _.Contains($"\"{name}\"") ? _.Replace(from, to) : _)];

        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => Read(word, [.. RunTypes(), .. types, widths, .. LengthTypes(), .. SmartTagTypes()]));

        await Assert.That(exception.Message).Contains(name);
    }

    /// <summary>
    /// A unit is added to both unions: that of Office 2010 and that of the later versions.
    /// </summary>
    [Test]
    public async Task WidthsCanHaveAUnit()
    {
        var type = ReadRunProperties().Types.Single(_ => _.Name.ToString() == width);

        await Assert.That(type.Attributes.Select(_ => $"{_.QName} {_.PropertyName} {_.Type}")).IsEquivalentTo(
            ["w:w Width StringValue", "w:type Type EnumValue"],
            CollectionOrdering.Matching);

        var added = type.Attributes[0].Validators
            .Skip(5)
            .Select(_ => $"{_.Name} {_.Version} {_.UnionId} {_.IsInitialVersion} {_.Arguments.Single().Name} {_.Arguments.Single().Value}");

        await Assert.That(added).IsEquivalentTo(
            [
                @"StringValidator Office2010 0 False Pattern -?[0-9]+(\.[0-9]+)?(mm|cm|in|pt|pc|pi)",
                @"StringValidator Office2013 1 True Pattern -?[0-9]+(\.[0-9]+)?(mm|cm|in|pt|pc|pi)",
            ],
            CollectionOrdering.Matching);
    }

    [Test]
    [Arguments("CT_TblWidth", "CT_TblOther")]
    [Arguments("?%", "?(%|pt)")]
    [Arguments("StringValue", "Int32Value")]
    public async Task FailsWhenWidthsWereCorrected(string from, string to)
    {
        var exception = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(word, [.. RunTypes(), .. ParagraphTypes(), widths.Replace(from, to), .. LengthTypes(), .. SmartTagTypes()]));

        await Assert.That(exception.Message).Contains(width);
    }

    [Test]
    public async Task FailsWhenSmartTagsWereAdded()
    {
        // The type
        var ofType = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(word, [.. SmartTagTypes(), Type(smartTag, choice)]));
        await Assert.That(ofType.Message).Contains(smartTag);

        // An element with runs
        var ofRuns = Assert.ThrowsExactly<InvalidOperationException>(
            () => Read(word, [.. SmartTagTypes().Select(_ => _.Replace("w:CT_Hyperlink/w:hyperlink", smartTag))]));
        await Assert.That(ofRuns.Message).Contains(customXml);
    }

    /// <summary>
    /// The classes of the types that are renamed keep their names, and the types that are added get one.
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

        await Assert.That(ReadClasses((wrongChartExtension, "DataDisplayOptions16"), (chartList, "ChartExtensionList"))).IsEquivalentTo(
            [
                $"{chartExtension} ChartExtension",
                $"{chartList} ChartExtensionList",
            ],
            CollectionOrdering.Matching);

        await Assert.That(ReadClasses(("p15:CT_PresetTransition/p15:prstTrans", "PresetTransition"))).IsEquivalentTo(
            [
                "p15:CT_PresetTransition/p15:prstTrans PresetTransition",
                $"{isNarration} IsNarration",
            ],
            CollectionOrdering.Matching);

        await Assert.That(ReadClasses((pivotSource, "PivotSource"))).IsEquivalentTo(
            [
                $"{pivotSource} PivotSource",
                "c:ST_Xstring/c15:name PivotTableName",
                "c:CT_UnsignedInt/c15:fmtId FormatId",
                $"{pivotOptions} PivotOptions",
                "c14:CT_BooleanFalse/c15:dropZoneFilter DropZoneFilter",
                "c14:CT_BooleanFalse/c15:dropZoneCategories DropZoneCategories",
                "c14:CT_BooleanFalse/c15:dropZoneData DropZoneData",
                "c14:CT_BooleanFalse/c15:dropZoneSeries DropZoneSeries",
                "c14:CT_BooleanFalse/c15:dropZonesVisible DropZonesVisible",
            ],
            CollectionOrdering.Matching);

        await Assert.That(ReadClasses((customXml, "CustomXmlRun"))).IsEquivalentTo(
            [
                $"{customXml} CustomXmlRun",
                $"{smartTag} SmartTagRun",
                "w:CT_SmartTagPr/w:smartTagPr SmartTagProperties",
                "w:CT_SmartTagType/w:smartTagType SmartTagType",
                "w:CT_OnOff/w:doNotEmbedSmartTags DoNotEmbedSmartTags",
                "w:CT_OnOff/w:saveSmartTagsAsXml SaveSmartTagsAsXml",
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
                Type(pivotExtension, pivotExtensionParticle),
                Type(pivotTableExtension, pivotTableExtensionParticle),
                Type(extension, extensionParticle),
            ]);

    static SchemaNamespace ReadPresentation(
        string transitions = transitionParticle,
        string shapes = shapeExtensionParticle,
        string properties = propertiesExtensionParticle,
        string comments = commentExtensionLeaf) =>
        Read(
            presentation,
            Type(transition, transitions, transitionChildren),
            Type(shapeExtension, shapes),
            Type(propertiesExtension, properties),
            Type(presentationExtension, extensionParticle),
            Type(placeholderExtension, placeholderParticle, placeholderChildren),
            comments);

    static SchemaNamespace ReadDrawing(string elements, string particle = extensionParticle) =>
        Read(drawingMain, Graphic(elements), Type(drawingExtension, particle));

    // The types with lengths and those around smart tags have to be there too
    static SchemaNamespace ReadRunProperties(string? changed = null, Func<string, string>? change = null) =>
        Read(
            word,
            [
                .. RunTypes(changed, change),
                .. ParagraphTypes(),
                widths,
                .. LengthTypes(),
                .. SmartTagTypes(),
            ]);

    static IEnumerable<string> RunTypes(string? changed = null, Func<string, string>? change = null) =>
        new[] {defaultRun, styleRun, listRun}
            .Select(_ => RunPropertiesType(_, _ == changed ? change : null));

    /// <summary>
    /// As in the schema files, with only the last elements.
    /// </summary>
    static IEnumerable<string> ParagraphTypes()
    {
        (string Name, string Property)[] level = [("w:CT_DecimalNumber/w:outlineLvl", "OutlineLevel")];
        (string Name, string Property)[] division = [("w:CT_NonZeroDecimalNumber/w:divId", "DivId"), ("w:CT_Cnf/w:cnfStyle", "ConditionalFormatStyle")];

        yield return Paragraph(paragraph, Sequence(Sequence(Group(level), Elements(division)), Elements(("w:CT_ParaRPr/w:rPr", "ParagraphMarkRunProperties"))), [.. level, .. division, ("w:CT_ParaRPr/w:rPr", "ParagraphMarkRunProperties")]);
        yield return Paragraph(earlierParagraph, Sequence(Group(level), Elements(division)), [.. level, .. division]);
        yield return Paragraph(styleParagraph, Sequence(Sequence(Group(level)), Elements(("w:CT_PPrChange/w:pPrChange", "ParagraphPropertiesChange"))), [.. level, ("w:CT_PPrChange/w:pPrChange", "ParagraphPropertiesChange")]);
        yield return Paragraph(listParagraph, Sequence(Group(level)), level);
        yield return Paragraph(defaultParagraph, Sequence(Group(level)), level);

        static string Paragraph(string name, string particle, (string Name, string Property)[] elements) =>
            Type(name, particle, $"[ {string.Join(", ", elements.Select(_ => $$"""{ "Name": "{{_.Name}}", "PropertyName": "{{_.Property}}" }"""))} ]");

        static string Sequence(params string[] items) =>
            $$"""{ "Kind": "Sequence", "Items": [ {{string.Join(", ", items)}} ] }""";

        static string Elements(params (string Name, string Property)[] elements) =>
            Sequence([.. elements.Select(_ => $$"""{ "Name": "{{_.Name}}", "Occurs": [ { "Max": 1 } ] }""")]);

        static string Group((string Name, string Property)[] elements) =>
            $$"""{ "Kind": "Group", "Occurs": [ { "Max": 1 } ], "Items": [ {{Elements(elements)}} ] }""";
    }

    // As it is in the schema files
    const string widths =
        $$"""
          {
            "Name": "{{width}}",
            "Summary": "",
            "BaseClass": "OpenXmlLeafElement",
            "Attributes": [
              {
                "QName": "w:w",
                "PropertyName": "Width",
                "Type": "StringValue",
                "PropertyComments": "Table Width Value",
                "Validators": [
                  { "Name": "NumberValidator", "Type": "w:ST_DecimalNumber", "Version": "Office2007" },
                  { "Name": "StringValidator", "Arguments": [ { "Type": "String", "Name": "Pattern", "Value": "-?[0-9]+(\\.[0-9]+)?%" } ], "Version": "Office2010", "UnionId": 0 },
                  { "Name": "NumberValidator", "Type": "w:ST_DecimalNumber", "Version": "Office2010", "UnionId": 0 },
                  { "Name": "StringValidator", "Arguments": [ { "Type": "String", "Name": "Pattern", "Value": "-?[0-9]+(\\.[0-9]+)?%" } ], "Version": "Office2013", "UnionId": 1, "IsInitialVersion": true },
                  { "Name": "NumberValidator", "Type": "w:ST_DecimalNumber", "Version": "Office2013", "UnionId": 1, "IsInitialVersion": true }
                ]
              },
              { "QName": "w:type", "PropertyName": "Type", "Type": "EnumValue", "PropertyComments": "Table Width Type" }
            ]
          }
          """;

    /// <summary>
    /// As in the schema files, with fewer elements.
    /// </summary>
    static string[] SmartTagTypes() =>
    [
        Type(
            customXml,
            """
            {
              "Kind": "Sequence",
              "Items": [
                { "Name": "w:CT_CustomXmlPr/w:customXmlPr", "Occurs": [ { "Max": 1 } ] },
                {
                  "Kind": "Group",
                  "Occurs": [ {} ],
                  "Items": [
                    {
                      "Kind": "Choice",
                      "Items": [
                        { "Name": "w:CT_Hyperlink/w:hyperlink" },
                        { "Name": "w:CT_SdtRun/w:sdt" },
                        { "Name": "w:CT_R/w:r", "Occurs": [ {} ] }
                      ]
                    }
                  ]
                }
              ]
            }
            """,
            """[ { "Name": "w:CT_Hyperlink/w:hyperlink" }, { "Name": "w:CT_SdtRun/w:sdt" }, { "Name": "w:CT_R/w:r" } ]"""),
        Type(
            settings,
            """
            {
              "Kind": "Sequence",
              "Items": [
                { "Name": "w:CT_ReadingModeInkLockDown/w:readModeInkLockDown", "Occurs": [ { "Max": 1 } ] },
                { "Name": "w:CT_ShapeDefaults/w:shapeDefaults", "Occurs": [ { "Max": 1 } ] },
                { "Name": "w:CT_String/w:decimalSymbol", "Occurs": [ { "Max": 1 } ] }
              ]
            }
            """,
            """
            [
              { "Name": "w:CT_ReadingModeInkLockDown/w:readModeInkLockDown" },
              { "Name": "w:CT_ShapeDefaults/w:shapeDefaults" },
              { "Name": "w:CT_String/w:decimalSymbol" }
            ]
            """),
        Type(
            webSettings,
            """{ "Kind": "Sequence", "Items": [ { "Name": "w:CT_TargetScreenSz/w:targetScreenSz", "Occurs": [ { "Max": 1 } ] } ] }""",
            """[ { "Name": "w:CT_TargetScreenSz/w:targetScreenSz", "PropertyName": "TargetScreenSize" } ]"""),
    ];

    /// <summary>
    /// As in the schema files, with only the attributes that are lengths, and one type for all of an element's.
    /// </summary>
    static IEnumerable<string> LengthTypes()
    {
        foreach (var (name, type, attributes) in lengths)
        {
            if (name.StartsWith(nonNegativeShort))
            {
                yield return Attributes(nonNegativeShort, type, attributes);
                yield return $$"""{ "Name": "{{name}}", "Summary": "", "BaseClass": "NonNegativeShortType", "IsDerived": true }""";
                yield return $$"""{ "Name": "{{nonNegativeShort}}w:bookFoldPrintingSheets", "Summary": "", "BaseClass": "NonNegativeShortType", "IsDerived": true }""";
            }
            else
            {
                yield return Attributes(name, type, attributes);
            }
        }

        static string Attributes(string name, string type, string[] attributes) =>
            $$"""{ "Name": "{{name}}", "Summary": "", "BaseClass": "", "Attributes": [ {{string.Join(", ", attributes.Select(_ => $$"""{ "QName": "{{_}}", "Type": "{{type}}", "PropertyComments": "" }"""))}} ] }""";
    }

    /// <summary>
    /// As in the schema files, with fewer elements in each group.
    /// </summary>
    static string RunPropertiesType(string name, Func<string, string>? change)
    {
        (string Name, string Property)[] direction = [("w:CT_OnOff/w:rtl", "RightToLeftText"), ("w:CT_OnOff/w:cs", "ComplexScript")];
        (string Name, string Property)[] changes = [("w:CT_RPrChange/w:rPrChange", "RunPropertiesChange")];

        (string Name, string Property)[][] groups =
        [
            [("w:CT_OnOff/w:b", "Bold"), ("w:CT_HpsMeasure/w:szCs", "FontSizeComplexScript")],
            [("w:CT_Underline/w:u", "Underline"), ("w:CT_VerticalAlignRun/w:vertAlign", "VerticalTextAlignment")],
            .. name == listRun ? [direction] : Array.Empty<(string, string)[]>(),
            [("w:CT_Em/w:em", "Emphasis"), ("w:CT_OnOff/w:specVanish", "SpecVanish")],
        ];

        var particle =
            $$"""
              {
                "Kind": "Sequence",
                "Items": [
                  { "Kind": "Group", "Items": [ { "Kind": "Sequence", "Items": [ {{string.Join(", ", groups.Select(Group))}} ] } ] },
                  {{Group(changes)}}
                ]
              }
              """;

        var children = groups
            .SelectMany(_ => _)
            .Concat(changes)
            .Select(_ => $$"""{ "Name": "{{_.Name}}", "PropertyName": "{{_.Property}}" }""");

        return Type(name, change?.Invoke(particle) ?? particle, $"[ {string.Join(", ", children)} ]");

        static string Group((string Name, string Property)[] elements) =>
            $$"""
              { "Kind": "Group", "Occurs": [ { "Max": 1 } ], "Items": [ { "Kind": "Sequence", "Items": [ {{string.Join(", ", elements.Select(_ => $$"""{ "Name": "{{_.Name}}", "Occurs": [ { "Max": 1 } ] }"""))}} ] } ] }
              """;
    }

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

    // The enums that are corrected have to be there too
    static SchemaNamespace Read(string targetNamespace, params string[] types) =>
        ReadWithEnums(targetNamespace, string.Join(", ", EnumsOf(targetNamespace)), types);

    /// <summary>
    /// As they are in the schema files.
    /// </summary>
    static string[] EnumsOf(string targetNamespace) =>
        targetNamespace switch
        {
            word =>
            [
                Enum(levelAlignment, "left", "center", "right"),
                Enum(tableAlignment, "left", "center", "right"),
                Enum(cellAlignment, "top", "center", "bottom"),
                Enum(footnotePosition, "pageBottom", "beneathText", "sectEnd"),
                Enum(captionPosition, "above", "below"),
            ],
            drawingMain => [Enum(textAnchor, "t", "ctr", "b")],
            spreadsheet => [Enum(formatAction, "blank", "formatting")],
            presentation => [Enum(masterRelation, "sameClick", "nextClick")],
            _ => [],
        };

    static string Enum(string name, params string[] values) =>
        $$"""{ "Type": "{{name}}", "Name": "Values", "Facets": [ {{string.Join(", ", values.Select(_ => $$"""{ "Value": "{{_}}" }"""))}} ] }""";

    static SchemaNamespace ReadWithEnums(string targetNamespace, string enums, params string[] types)
    {
        var json = $$"""{ "TargetNamespace": "{{targetNamespace}}", "Types": [ {{string.Join(", ", types)}} ], "Enums": [ {{enums}} ] }""";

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
