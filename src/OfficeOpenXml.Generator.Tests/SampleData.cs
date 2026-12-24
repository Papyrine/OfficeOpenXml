namespace DocumentFormat.OpenXml.Generator.Tests;

/// <summary>
/// A tiny made-up schema in the same format as the files in the data folder.
/// </summary>
internal static class SampleData
{
    public static readonly DataFile Namespaces = new(
        "Namespace",
        """
        [
          { "Prefix": "", "Uri": "" },
          { "Prefix": "xsd", "Uri": "http://www.w3.org/2001/XMLSchema" },
          { "Prefix": "s", "Uri": "http://sample.org/main" },
          { "Prefix": "s14", "Uri": "urn:sample-org:extra", "Version": "Office2010" }
        ]
        """);

    public static readonly DataFile TypedNamespaces = new(
        "TypedNamespace",
        """
        [
          { "Prefix": "s", "Namespace": "Sample.Main" },
          { "Prefix": "s14", "Namespace": "Sample.Extra" }
        ]
        """);

    public static readonly DataFile TypedSchema = new(
        "TypedSchema",
        """
        [
          { "Name": "s:CT_Document/s:document", "ClassName": "Document", "PartClassName": "MainDocumentPart" },
          { "Name": "s:CT_Slide/s:slide", "ClassName": "Slide", "PartClassName": "SlidePart" },
          { "Name": "s:CT_Settings/s:settings", "ClassName": "Settings" },
          { "Name": "s:CT_Shape/", "ClassName": "ShapeType" },
          { "Name": "xsd:string/s:text", "ClassName": "Text" },
          { "Name": "s14:CT_Effect/s14:effect", "ClassName": "Effect" }
        ]
        """);

    public static readonly DataFile MainSchema = new(
        "Schema",
        """
        {
          "TargetNamespace": "http://sample.org/main",
          "Types": [
            {
              "Name": "s:CT_Document/s:document",
              "Summary": "Sample document.",
              "Part": "MainDocumentPart",
              "CompositeType": "OneSequence",
              "BaseClass": "OpenXmlCompositeElement",
              "Attributes": [
                {
                  "QName": "s:version",
                  "Type": "StringValue",
                  "PropertyComments": "Version",
                  "Validators": [
                    { "Name": "RequiredValidator" },
                    { "Name": "StringValidator", "Arguments": [ { "Type": "Long", "Name": "MaxLength", "Value": "10" } ] },
                    {
                      "Name": "StringValidator",
                      "Version": "Office2013",
                      "IsInitialVersion": true,
                      "Arguments": [
                        { "Type": "Boolean", "Name": "IsToken", "Value": "True" },
                        { "Type": "String", "Name": "Pattern", "Value": "\\d+" }
                      ]
                    },
                    { "Name": "OfficeVersionValidator", "Arguments": [ { "Type": "Version", "Value": "Office2016" } ] },
                    { "Name": "NumberValidator", "Type": "xsd:int", "IsList": true, "Version": "Office2016" }
                  ]
                },
                {
                  "QName": ":align",
                  "Type": "EnumValue<Sample.Main.AlignValues>",
                  "Version": "Office2010",
                  "PropertyComments": "Alignment",
                  "Validators": [
                    { "Name": "EnumValidator", "Type": "s:ST_Align", "UnionId": 0 },
                    { "Name": "NumberValidator", "Type": "xsd:int", "UnionId": 0 }
                  ]
                }
              ],
              "Children": [
                { "Name": "xsd:string/s:text", "PropertyName": "Text" },
                { "Name": "s14:CT_Effect/s14:effect", "PropertyName": "Effect", "PropertyComments": "Text effect" }
              ],
              "Particle": {
                "Kind": "Sequence",
                "Items": [
                  { "Name": "xsd:string/s:text", "Occurs": [ { "Max": 1 } ] },
                  {
                    "Kind": "Choice",
                    "Items": [
                      { "Name": "s14:CT_Effect/s14:effect", "InitialVersion": "Office2010" },
                      { "Kind": "Any", "Namespace": "##other" }
                    ]
                  }
                ]
              }
            },
            {
              "Name": "s:CT_Slide/s:slide",
              "Summary": "Sample slide.",
              "Part": "SlidePart",
              "BaseClass": "OpenXmlLeafElement",
              "IsLeafElement": true
            },
            {
              "Name": "s:CT_Settings/s:settings",
              "Summary": "Sample settings.",
              "BaseClass": "OpenXmlPartRootElement",
              "IsLeafElement": true
            },
            {
              "Name": "s:CT_Shape/",
              "Summary": "Sample base class.",
              "BaseClass": "OpenXmlLeafElement",
              "IsAbstract": true,
              "IsLeafElement": true
            },
            {
              "Name": "xsd:string/s:text",
              "Summary": "Sample text.",
              "BaseClass": "OpenXmlLeafTextElement",
              "IsLeafText": true
            }
          ],
          "Enums": [
            {
              "Type": "s:ST_Align",
              "Name": "AlignValues",
              "Facets": [
                { "Value": "far-left", "Comments": "Far left" },
                { "Value": "start", "Name": "Start", "Version": "Office2010" }
              ]
            }
          ]
        }
        """);

    public static readonly DataFile ExtraSchema = new(
        "Schema",
        """
        {
          "TargetNamespace": "urn:sample-org:extra",
          "Types": [
            {
              "Name": "s14:CT_Effect/s14:effect",
              "Summary": "Sample effect.",
              "BaseClass": "ShapeType",
              "Version": "Office2010",
              "IsLeafElement": true
            }
          ]
        }
        """);

    public static readonly DataFile Schematrons = new(
        "Schematron",
        """
        [
          { "Context": "s:document", "Test": "string-length(@s:version) <= 10", "App": "Word" }
        ]
        """);

    public static readonly DataFile WordprocessingDocument = new(
        "Part",
        """
        {
          "Name": "WordprocessingDocument",
          "Base": "OpenXmlPackage",
          "Paths": {},
          "Children": [
            { "ApiName": "MainDocumentPart", "Name": "MainDocumentPart", "MinOccursIsNonZero": true }
          ]
        }
        """);

    // References itself through the notes, and has a data part, which isn't a part the package can create
    public static readonly DataFile MainDocumentPart = new(
        "Part",
        """
        {
          "Root": "s:CT_Document",
          "Name": "MainDocumentPart",
          "Base": "OpenXmlPart",
          "ContentType": "application/sample+xml",
          "RelationshipType": "http://sample.org/relationships/document",
          "Target": "document",
          "RootElement": "document",
          "Paths": { "General": "word" },
          "Children": [
            { "ApiName": "NotesPart", "Name": "NotesPart", "HasFixedContent": true },
            { "ApiName": "ImageParts", "Name": "ImagePart", "MaxOccursGreatThanOne": true },
            { "ApiName": "VideoRelationships", "Name": "VideoRelationship", "MaxOccursGreatThanOne": true, "IsDataPartReference": true }
          ]
        }
        """);

    public static readonly DataFile NotesPart = new(
        "Part",
        """
        {
          "Name": "NotesPart",
          "Base": "OpenXmlPart",
          "ContentType": "application/notes+xml",
          "RelationshipType": "http://sample.org/relationships/notes",
          "Target": "notes",
          "Version": "Office2013",
          "Paths": { "General": "." },
          "Children": [
            { "ApiName": "MainDocumentPart", "Name": "MainDocumentPart" }
          ]
        }
        """);

    public static readonly DataFile ImagePart = new(
        "Part",
        """
        {
          "Name": "ImagePart",
          "Base": "OpenXmlPart",
          "RelationshipType": "http://sample.org/relationships/image",
          "Target": "image",
          "Extension": ".bin",
          "Paths": { "General": "media", "Word": "word/media", "Excel": "xl/media" }
        }
        """);

    // Nothing in the package refers to this part
    public static readonly DataFile SlidePart = new(
        "Part",
        """
        {
          "Name": "SlidePart",
          "Base": "OpenXmlPart",
          "RelationshipType": "http://sample.org/relationships/slide",
          "Target": "slide",
          "Paths": { "General": "ppt" }
        }
        """);

    public static readonly DataFile[] All =
    [
        Namespaces,
        TypedNamespaces,
        TypedSchema,
        MainSchema,
        ExtraSchema,
        Schematrons,
        WordprocessingDocument,
        MainDocumentPart,
        NotesPart,
        ImagePart,
        SlidePart,
    ];

    /// <summary>
    /// The sample data with one file swapped for another.
    /// </summary>
    public static IEnumerable<DataFile> Replace(DataFile original, DataFile replacement) =>
        All.Select(_ => _ == original ? replacement : _);
}
