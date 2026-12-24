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
    [Arguments("<!-- a -->")]
    [Arguments("<?a b?>")]
    [Arguments("a")]
    [Arguments("<![CDATA[a]]>")]
    public async Task IsKeptWhenReading(string text)
    {
        var xml = $"<w:p {namespaceDeclaration}>{text}<w:r /></w:p>";
        (string Name, Func<OpenXmlElement, object> Read)[] members =
        [
            ("HasAttributes", _ => _.HasAttributes),
            ("GetAttributes", _ => _.GetAttributes()),
            ("ExtendedAttributes", _ => _.ExtendedAttributes),
            ("NamespaceDeclarations", _ => _.NamespaceDeclarations),
            ("MCAttributes", _ => _.MCAttributes),
            ("GetHashCode", _ => OpenXmlElementComparers.Default.GetHashCode(_)),
            ("Equals", _ => OpenXmlElementComparers.Default.Equals(_, _.CloneNode(true)))
        ];

        using (Assert.Multiple())
        {
            foreach (var (name, read) in members)
            {
                var paragraph = new Paragraph(xml);
                read(paragraph.FirstChild!);
                await Assert.That(paragraph.OuterXml).IsEqualTo(xml).Because($"{name} only reads");
            }
        }
    }

    [Test]
    [Arguments("<!-- a -->", "<!-- b -->")]
    [Arguments("a", "b")]
    [Arguments("a", "<![CDATA[a]]>")]
    public async Task IsCompared(string text, string otherText)
    {
        static Paragraph Load(string text)
        {
            var paragraph = new Paragraph($"<w:p {namespaceDeclaration}>{text}<w:r /></w:p>");
            paragraph.MakeSureParsed();
            return paragraph;
        }

        using (Assert.Multiple())
        {
            foreach (var requireParsed in new[] {false, true})
            {
                var comparer = OpenXmlElementComparers.Create(new()
                {
                    RequireParsed = requireParsed
                });

                await Assert.That(comparer.Equals(Load(text), Load(text))).IsTrue();
                await Assert.That(comparer.Equals(Load(text), Load(otherText))).IsFalse();
            }
        }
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
