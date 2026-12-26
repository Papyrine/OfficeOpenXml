// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests;

public class OpenXmlElementEqualityTest
{
    [Test]
    public async Task NullTest()
    {
        var paragraphOuterXmlrsidP001 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
        var para = new Paragraph(paragraphOuterXmlrsidP001);

#pragma warning disable xUnit2003 // Do not use equality check to test for null value
        await Assert.That(OpenXmlElementComparers.Default.Equals(null!, para)).IsFalse();
#pragma warning restore xUnit2003 // Do not use equality check to test for null value
    }

    [Test]
    public async Task ReferenceEqualsTest()
    {
        // C:\src\Open-XML-SDK\data\schemas\schemas_openxmlformats_org_wordprocessingml_2006_main.json :: 13537
        var paragraphOuterXmlrsidP001 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
        var para = new Paragraph(paragraphOuterXmlrsidP001);

        await Assert.That(OpenXmlElementComparers.Default.Equals(para, para)).IsTrue();
    }

    [Test]
    public async Task AttributeTest()
    {
        // C:\src\Open-XML-SDK\data\schemas\schemas_openxmlformats_org_wordprocessingml_2006_main.json :: 13537
        var paragraphOuterXmlrsidP001 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
        var paragraphOuterXmlrsidP002 = "<w:p w:rsidP=\"002\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
        var para = new Paragraph(paragraphOuterXmlrsidP001);
        var paraDifferentAttributeValue = new Paragraph(paragraphOuterXmlrsidP002);

        await Assert.That(OpenXmlElementComparers.Default.Equals(para, para)).IsTrue();

        // Different attribute values should not be the same.
        await Assert.That(OpenXmlElementComparers.Default.Equals(para, paraDifferentAttributeValue)).IsFalse();

        para.MakeSureParsed();
        paraDifferentAttributeValue.MakeSureParsed();

        // Different attribute values should not be the same.
        await Assert.That(OpenXmlElementComparers.Default.Equals(para, paraDifferentAttributeValue)).IsFalse();
    }

    /// <summary>
    /// Test that shows extended attributes are considered in equality.
    /// </summary>
    [Test]
    public async Task ExtendedAttributeTest()
    {
        // C:\src\Open-XML-SDK\data\schemas\schemas_openxmlformats_org_wordprocessingml_2006_main.json :: 13537
        var paragraphWithFooExtendedAttribute = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" foo=\"bar\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
        var paragraphWithFooExtendedAttributeDifferent = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" foo=\"different\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
        var paragraphWithBarExtendedAttribute = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" bar=\"different\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
        var paragraphWithBarNoExtendedAttribute = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
        var para = new Paragraph(paragraphWithFooExtendedAttribute);
        var para2 = new Paragraph(paragraphWithFooExtendedAttribute);
        var paraFooExtendedAttribute = new Paragraph(paragraphWithFooExtendedAttributeDifferent);
        var paraBarExtendedAttribute = new Paragraph(paragraphWithBarExtendedAttribute);
        var paraNoExtendedAttribute = new Paragraph(paragraphWithBarNoExtendedAttribute);

        await Assert.That(OpenXmlElementComparers.Default.Equals(para, para)).IsTrue(); // Ref equality should always be equal.
        await Assert.That(OpenXmlElementComparers.Default.Equals(para, para2)).IsTrue(); // Identity equality.

        para.MakeSureParsed();
        para2.MakeSureParsed();
        paraFooExtendedAttribute.MakeSureParsed();
        paraBarExtendedAttribute.MakeSureParsed();
        paraNoExtendedAttribute.MakeSureParsed();

        // Extended attributes with same attribute name but different value.
        await Assert.That(OpenXmlElementComparers.Default.Equals(para, paraFooExtendedAttribute)).IsFalse();

        var comparerWithoutExtendedAttributes = OpenXmlElementComparers.Create(new()
        {
            IncludeExtendedAttributes = false
        });

        // Unless extended attributes are not considered.
        await Assert.That(comparerWithoutExtendedAttributes.Equals(para, paraFooExtendedAttribute)).IsTrue();

        // Extended attribute with different attribute name.
        await Assert.That(OpenXmlElementComparers.Default.Equals(para, paraBarExtendedAttribute)).IsFalse();

        // Unless extended attributes are not considered.
        await Assert.That(comparerWithoutExtendedAttributes.Equals(para, paraBarExtendedAttribute)).IsTrue();

        // With different amount of extended attributes.
        await Assert.That(OpenXmlElementComparers.Default.Equals(para, paraNoExtendedAttribute)).IsFalse();

        // Unless extended attributes are not considered.
        await Assert.That(comparerWithoutExtendedAttributes.Equals(para, paraNoExtendedAttribute)).IsTrue();
    }

    [Test]
    public async Task DifferentChildValueTest()
    {
        // C:\src\Open-XML-SDK\data\schemas\schemas_openxmlformats_org_wordprocessingml_2006_main.json :: 13537
        var paraChildRun1Xml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 1.</w:t></w:r></w:p>";
        var paraChildRun2Xml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
        var paraChildRun1 = new Paragraph(paraChildRun1Xml);
        var paraChildRun2 = new Paragraph(paraChildRun2Xml);

        await Assert.That(OpenXmlElementComparers.Default.Equals(paraChildRun1, paraChildRun2)).IsFalse();

        paraChildRun1.MakeSureParsed();
        paraChildRun2.MakeSureParsed();

        await Assert.That(OpenXmlElementComparers.Default.Equals(paraChildRun1, paraChildRun2)).IsFalse();
    }

    /// <summary>
    /// Test that documents the specified order of children matters for unparsed equality checks, but not parse equality checks.
    /// </summary>
    [Test]
    public async Task ChildrenOrderingSameButDifferentNamespace()
    {
        var paraXml1 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><m:r xmlns:m=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/><w:r/></w:p>";
        var paraXml2 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r/><m:r xmlns:m=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/></w:p>";
        var para1 = new Paragraph(paraXml1);
        var para2 = new Paragraph(paraXml2);

        await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();

        para1.MakeSureParsed();
        para2.MakeSureParsed();

        await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();
    }

    /// <summary>
    /// Test that documents the specified order of children isn't guaranteed for equality.
    /// </summary>
    [Test]
    public async Task ChildrenOrderingDifferentChildren()
    {
        var paraXml1 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:sdt/><w:r/></w:p>";
        var paraXml2 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r/><w:sdt/></w:p>";
        var para1 = new Paragraph(paraXml1);
        var para2 = new Paragraph(paraXml2);

        await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();

        para1.MakeSureParsed();
        para2.MakeSureParsed();

        await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();
    }

    [Test]
    public async Task DifferentAmountOfChildrenTest()
    {
        var paraChildRun1Xml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r/></w:p>";
        var paraChildRun2Xml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r/><w:t/></w:p>";
        var paraChildRun1 = new Paragraph(paraChildRun1Xml);
        var paraChildRun2 = new Paragraph(paraChildRun2Xml);

        await Assert.That(OpenXmlElementComparers.Default.Equals(paraChildRun1, paraChildRun2)).IsFalse();

        paraChildRun1.MakeSureParsed();
        paraChildRun2.MakeSureParsed();

        await Assert.That(OpenXmlElementComparers.Default.Equals(paraChildRun1, paraChildRun2)).IsFalse();
    }

    /// <summary>
    /// Test that shows namespaces is considered for equality.
    /// </summary>
    [Test]
    public async Task NamespaceDifferenceTest()
    {
        // C:\src\Open-XML-SDK\data\schemas\schemas_openxmlformats_org_wordprocessingml_2006_main.json :: 13537
        var paraChildRun1Xml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 1.</w:t></w:r></w:p>";
        var paraChildRun2Xml = "<q:p q:rsidP=\"001\" xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><q:r><q:t>Run Text.</q:t><q:t>Run 1.</q:t></q:r></q:p>";
        var paraChildRun1 = new Paragraph(paraChildRun1Xml);
        var paraChildRun2 = new Paragraph(paraChildRun2Xml);

        await Assert.That(OpenXmlElementComparers.Default.Equals(paraChildRun1, paraChildRun2)).IsFalse();

        paraChildRun1.MakeSureParsed();
        paraChildRun2.MakeSureParsed();

        await Assert.That(OpenXmlElementComparers.Default.Equals(paraChildRun1, paraChildRun2)).IsFalse();
    }

    /// <summary>
    /// Test that documents the specified order of attributes matters for unparsed equality checks, but not parse equality checks.
    /// </summary>
    [Test]
    public async Task AttributeOrderingTest()
    {
        var paraXml1 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:rsidR=\"123\"/>";
        var paraXml2 = "<w:p w:rsidR=\"123\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:rsidP=\"001\"/>";
        var para1 = new Paragraph(paraXml1);
        var para2 = new Paragraph(paraXml2);

        // While unparsed, there is no guarantees for ordering on attributes fpr equality.
        // The order in the input XML doc is used.
        await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();

        para1.MakeSureParsed();
        para2.MakeSureParsed();

        // After parsing the order from schema is used.
        await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsTrue();
    }

    /// <summary>
    /// Test that documents the specified order of extended attributes matters for equality.
    /// </summary>
    [Test]
    public async Task ExtendedAttributeOrderingTest()
    {
        var paraChildRun1Xml = "<w:p w:rsidR=\"123\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" foo1=\"bar1\" foo2=\"bar2\"/>";
        var paraChildRun2Xml = "<w:p w:rsidR=\"123\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" foo2=\"bar2\" foo1=\"bar1\" />";
        var para1 = new Paragraph(paraChildRun1Xml);
        var para2 = new Paragraph(paraChildRun2Xml);

        await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();

        // Order is still important after parsing, since schema doesn't define order for extended attributes.
        para1.MakeSureParsed();
        para2.MakeSureParsed();

        await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();
    }

    /// <summary>
    /// Test that shows Markup Compatibility Attributes are accounted for for equality.
    /// </summary>
    [Test]
    public async Task MarkupAttributeTest()
    {
        var xml = "<w:p w:rsidR=\"123\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/>";
        var para1 = new Paragraph(xml);
        var para2 = new Paragraph(xml);

        await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsTrue();

        para2.SetPreserveElements("*");

        await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();

        para1.SetPreserveAttributes("*");

        // Test that different MC attributes are not equal.
        await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();

        // Unless it is selected that it shouldn't be considered in equality tests.
        await Assert.That(OpenXmlElementComparers.Create(new()
        {
            IncludeMCAttributes = false
        }).Equals(para1, para1)).IsTrue();
    }

    /// <summary>
    /// Test that shows <see cref="OpenXmlElementEqualityOptions.RequireParsed"/> will triggering parsing.
    /// </summary>
    [Test]
    public async Task IgnoreParseTest()
    {
        var paraXml1 = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:rsidR=\"123\"/>";
        var paraXml2 = "<w:p w:rsidR=\"123\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:rsidP=\"001\"/>";
        var para1 = new Paragraph(paraXml1);
        var para2 = new Paragraph(paraXml2);

        // While unparsed, there is no guarantees for ordering on attributes fpr equality.
        // The order in the input XML doc is used. Use Comparer to ensure parsed.
        await Assert.That(OpenXmlElementComparers.Default.Equals(para1, para2)).IsFalse();
        await Assert.That(OpenXmlElementComparers.Create(new()
        {
            RequireParsed = true
        }).Equals(para1, para2)).IsTrue();
    }

    /// <summary>
    /// Test that documents that GetHashCode is stable, allowing for GetHashCode/Equals to be used in dictionary/hashset.
    /// </summary>
    [Test]
    public async Task GetHashCodeEqualityTest()
    {
        var hs = new HashSet<OpenXmlElement>(OpenXmlElementComparers.Default);

        var paraXml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 1.</w:t></w:r></w:p>";
        var para1 = new Paragraph(paraXml);
        var para2 = new Paragraph(paraXml);

        para1.MakeSureParsed();
        para2.MakeSureParsed();

        hs.Add(para1);

        await Assert.That(hs).Contains(para2);
    }

    const string wordNamespace = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    const string sheetViewXml = "<x:sheetView workbookViewId=\"0\" xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><x:selection sqref=\"A1 B2:C3\"/></x:sheetView>";

    static readonly IEqualityComparer<OpenXmlElement> parsedComparer = OpenXmlElementComparers.Create(new()
    {
        RequireParsed = true
    });

    [Test]
    [Arguments("w:val=\"left\" w:pos=\"garbage\"", "w:val=\"left\" w:pos=\"garbage\"", true)]
    [Arguments("w:val=\"left\" w:pos=\"garbage\"", "w:val=\"left\" w:pos=\"other\"", false)]
    [Arguments("w:val=\"left\" w:pos=\"garbage\"", "w:val=\"left\" w:pos=\"100\"", false)]
    [Arguments("w:val=\"left\" w:pos=\"100\"", "w:val=\"left\" w:pos=\" 100 \"", true)]
    [Arguments("w:val=\"left\" w:pos=\"100\"", "w:val=\"left\" w:pos=\"101\"", false)]
    [Arguments("w:val=\"garbage\" w:pos=\"100\"", "w:val=\"garbage\" w:pos=\"100\"", true)]
    [Arguments("w:val=\"garbage\" w:pos=\"100\"", "w:val=\"other\" w:pos=\"100\"", false)]
    [Arguments("w:val=\"left\" w:pos=\"\"", "w:val=\"left\" w:pos=\"\"", true)]
    [Arguments("w:val=\"left\" w:pos=\"\"", "w:val=\"left\" w:pos=\"100\"", false)]
    public async Task MalformedAttributeValuesDoNotThrow(string firstAttributes, string secondAttributes, bool expected)
    {
        var first = new Tabs($"<w:tabs {wordNamespace}><w:tab {firstAttributes}/></w:tabs>");
        var second = new Tabs($"<w:tabs {wordNamespace}><w:tab {secondAttributes}/></w:tabs>");

        await Assert.That(parsedComparer.Equals(first, second)).IsEqualTo(expected);
        await Assert.That(OpenXmlElementComparers.Default.Equals(first.FirstChild!, second.FirstChild!)).IsEqualTo(expected);

        var firstHash = parsedComparer.GetHashCode(first);
        var secondHash = parsedComparer.GetHashCode(second);

        if (expected)
        {
            await Assert.That(secondHash).IsEqualTo(firstHash);
        }
    }

    [Test]
    public async Task ListValueAttributesWithSameTextAreEqual()
    {
        var first = new Spreadsheet.SheetView(sheetViewXml).GetFirstChild<Spreadsheet.Selection>()!;
        var second = new Spreadsheet.SheetView(sheetViewXml).GetFirstChild<Spreadsheet.Selection>()!;

        await Assert.That(parsedComparer.Equals(first, second)).IsTrue();
        await Assert.That(OpenXmlElementComparers.Default.Equals(first, second)).IsTrue();
        await Assert.That(parsedComparer.GetHashCode(second)).IsEqualTo(parsedComparer.GetHashCode(first));

        second.SequenceOfReferences = new()
        {
            InnerText = "A1 B3"
        };

        await Assert.That(parsedComparer.Equals(first, second)).IsFalse();
    }

    // HasValue parses the items but keeps the text, which was then still compared after an item was changed
    [Test]
    public async Task ChangedItemOfAListValueIsCompared()
    {
        var first = new Spreadsheet.SheetView(sheetViewXml).GetFirstChild<Spreadsheet.Selection>()!;
        var second = new Spreadsheet.SheetView(sheetViewXml).GetFirstChild<Spreadsheet.Selection>();
        var references = second!.SequenceOfReferences;

        await Assert.That(references!.HasValue).IsTrue();
        await Assert.That(parsedComparer.Equals(first, second)).IsTrue();
        var hash = parsedComparer.GetHashCode(second);

        var item = references.Items.First();
        var original = item.Value;
        item.Value = "Z9";

        await Assert.That(parsedComparer.Equals(first, second)).IsFalse();
        await Assert.That(parsedComparer.GetHashCode(second)).IsNotEqualTo(hash);

        item.Value = original;

        await Assert.That(parsedComparer.Equals(first, second)).IsTrue();
        await Assert.That(parsedComparer.GetHashCode(second)).IsEqualTo(hash);
    }

    [Test]
    public async Task ElementsWithEqualListValuesAreFoundInHashSet()
    {
        var first = new Spreadsheet.SheetView(sheetViewXml);
        var second = new Spreadsheet.SheetView(sheetViewXml);
        var set = new HashSet<OpenXmlElement>(parsedComparer)
        {
            first
        };

        await Assert.That(set.Contains(second)).IsTrue();
    }

    [Test]
    [Arguments("<u:foo xmlns:u=\"urn:a\"/>", "<u:bar xmlns:u=\"urn:a\"/>")]
    [Arguments("<u:foo xmlns:u=\"urn:a\"/>", "<u:foo xmlns:u=\"urn:b\"/>")]
    [Arguments("<u:foo xmlns:u=\"urn:a\">one</u:foo>", "<u:foo xmlns:u=\"urn:a\">two</u:foo>")]
    public async Task UnknownElementsWithDifferentNameOrTextAreNotEqual(string first, string second)
    {
        var firstParagraph = new Paragraph($"<w:p {wordNamespace}>{first}</w:p>");
        var secondParagraph = new Paragraph($"<w:p {wordNamespace}>{second}</w:p>");

        await Assert.That(firstParagraph.FirstChild).IsTypeOf<OpenXmlUnknownElement>();
        await Assert.That(parsedComparer.Equals(firstParagraph, secondParagraph)).IsFalse();
        await Assert.That(parsedComparer.Equals(firstParagraph.FirstChild!, secondParagraph.FirstChild!)).IsFalse();
        await Assert.That(OpenXmlElementComparers.Default.Equals(firstParagraph.FirstChild!, secondParagraph.FirstChild!)).IsFalse();
        await Assert.That(parsedComparer.GetHashCode(secondParagraph.FirstChild!)).IsNotEqualTo(parsedComparer.GetHashCode(firstParagraph.FirstChild!));
    }

    [Test]
    public async Task IdenticalUnknownElementsAreEqual()
    {
        const string xml = $"<w:p {wordNamespace}><u:foo u:a=\"1\" xmlns:u=\"urn:a\">one</u:foo></w:p>";
        var first = new Paragraph(xml);
        var second = new Paragraph(xml);

        await Assert.That(parsedComparer.Equals(first, second)).IsTrue();
        await Assert.That(OpenXmlElementComparers.Default.Equals(first.FirstChild!, second.FirstChild!)).IsTrue();
        await Assert.That(parsedComparer.GetHashCode(second)).IsEqualTo(parsedComparer.GetHashCode(first));
    }
}
