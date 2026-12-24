using OfficeOpenXml.Packaging;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests;

/// <summary>
/// Checks that text is still the same after it is loaded and written again, in the places where elements don't usually have any.
/// </summary>
public class TextNodeTests
{
    const string namespaceDeclaration = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    [Test]
    [Arguments("a &amp; b &lt;c&gt; &amp;amp; \"d\" 'e'")]
    [Arguments("a&#xD;b")]
    [Arguments("<![CDATA[a & b <c>]]>")]
    public async Task NextToChildElements(string text)
    {
        var xml = $"<w:p {namespaceDeclaration}>{text}<w:r /></w:p>";
        var paragraph = new Paragraph(xml);

        await Assert.That(paragraph.ChildElements.Count).IsEqualTo(2);
        await Assert.That(paragraph.OuterXml).IsEqualTo(xml);
        await Assert.That(paragraph.CloneNode(true).OuterXml).IsEqualTo(xml);
    }

    [Test]
    [Arguments("a &amp; b &lt;c&gt;", "a & b <c>")]
    [Arguments("<![CDATA[a & b <c>]]>", "a & b <c>")]
    [Arguments(" &#xD; ", " \r ")]
    public async Task NextToChildElementsOfTextElement(string text, string expected)
    {
        var xml = $"<w:r {namespaceDeclaration}><w:t xml:space=\"preserve\">{text}<w:br /></w:t></w:r>";
        var run = new Run(xml);

        await Assert.That(run.GetFirstChild<Text>()!.Text).IsEqualTo(expected);
        await Assert.That(run.OuterXml).IsEqualTo(xml);
    }

    [Test]
    [Arguments("a &amp; b &lt;c&gt;")]
    [Arguments("<![CDATA[a & b <c>]]>")]
    public async Task InUnknownElement(string text)
    {
        var element = (OpenXmlUnknownElement)new Paragraph($"<w:p {namespaceDeclaration}><a:b xmlns:a=\"urn:a\">{text}</a:b></w:p>").FirstChild!;

        await Assert.That(element.HasChildren).IsFalse();
        await Assert.That(element.Text).IsEqualTo("a & b <c>");
        await Assert.That(element.OuterXml).IsEqualTo("<a:b xmlns:a=\"urn:a\">a &amp; b &lt;c&gt;</a:b>");
    }

    [Test]
    public async Task InSavedPart()
    {
        const string Text = "a &amp; b &lt;c&gt;";
        using var stream = new MemoryStream();

        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var paragraph = new Paragraph($"<w:p {namespaceDeclaration}>{Text}<w:r /></w:p>");

            // Elements that aren't parsed are saved with the XML they were created from
            await Assert.That(paragraph.ChildElements.Count).IsEqualTo(2);

            document.AddMainDocumentPart().Document = new(new Body(paragraph));
        }

        using (var document = WordprocessingDocument.Open(stream, false))
        {
            var main = document.MainDocumentPart!;

            await Assert.That(main.Document!.Body!.InnerXml).Contains($"{Text}<w:r />");

            using var reader = OpenXmlReader.Create(main, readMiscNodes: true);

            while (reader.Read() && reader.ElementType != typeof(OpenXmlMiscNode))
            {
            }

            await Assert.That(reader.LoadCurrentElement()!.OuterXml).IsEqualTo(Text);
        }
    }
}
