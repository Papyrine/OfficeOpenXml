using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests;

/// <summary>
/// ISO Strict has other names and values for some attributes, which are translated when they are read. Text and readers
/// are read without knowing which of the two their document is, so the namespace has to tell. Transitional ones used to
/// be translated too, so a left indentation wasn't in <see cref="Indentation.Left"/>.
/// </summary>
public class StrictAttributeTests
{
    const string transitional = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";

    static string Properties(string uri) =>
        $"""<w:pPr xmlns:w="{uri}"><w:ind w:left="10" w:right="20" /><w:jc w:val="start" /></w:pPr>""";

    public static IEnumerable<Func<(string, Func<string, ParagraphProperties>)>> Reads()
    {
        (string, Func<string, ParagraphProperties>)[] reads =
        [
            ("Constructor", _ => new(Properties(_))),
            ("OuterXml", _ => new()
            {
                OuterXml = Properties(_)
            }),
            ("InnerXml", _ =>
            {
                var paragraph = new Paragraph
                {
                    InnerXml = Properties(_)
                };
                return paragraph.ParagraphProperties!;
            }),
            ("LoadCurrentElement", _ =>
            {
                using var document = CreateDocument(_);
                using var reader = OpenXmlReader.Create(document.MainDocumentPart!);
                reader.Read();
                while (reader.ElementType != typeof(ParagraphProperties))
                {
                    reader.Read();
                }

                return (ParagraphProperties) reader.LoadCurrentElement()!;
            }),
            ("LoadCurrentElement of the children", _ =>
            {
                using var document = CreateDocument(_);
                using var reader = OpenXmlReader.Create(document.MainDocumentPart!);
                reader.Read();
                var properties = new ParagraphProperties();
                while (reader.ElementType != typeof(ParagraphProperties))
                {
                    reader.Read();
                }

                reader.ReadFirstChild();
                do
                {
                    properties.AppendChild(reader.LoadCurrentElement());
                } while (reader.ReadNextSibling());

                return properties;
            })
        ];

        return reads.Select(_ => new Func<(string, Func<string, ParagraphProperties>)>(() => _));
    }

    static WordprocessingDocument CreateDocument(string uri)
    {
        var document = WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
        var xml = $"""<w:document xmlns:w="{uri}"><w:body><w:p>{Properties(uri)}</w:p></w:body></w:document>""";
        document.AddMainDocumentPart().FeedData(new MemoryStream(Encoding.UTF8.GetBytes(xml)));
        return document;
    }

    [Test]
    [MethodDataSource(nameof(Reads))]
    public async Task TransitionalAttributesAreKept(string name, Func<string, ParagraphProperties> read)
    {
        var properties = read(transitional);

        await Assert.That(properties.Indentation!.Left?.Value).IsEqualTo("10").Because(name);
        await Assert.That(properties.Indentation.Right?.Value).IsEqualTo("20").Because(name);
        await Assert.That(properties.Indentation.Start).IsNull().Because(name);
        await Assert.That(properties.Indentation.End).IsNull().Because(name);
        await Assert.That(properties.Justification!.Val!.InnerText).IsEqualTo("start").Because(name);
    }

    [Test]
    [MethodDataSource(nameof(Reads))]
    public async Task StrictAttributesAreTranslated(string name, Func<string, ParagraphProperties> read)
    {
        var properties = read(strict);

        await Assert.That(properties.Indentation!.Start?.Value).IsEqualTo("10").Because(name);
        await Assert.That(properties.Indentation.End?.Value).IsEqualTo("20").Because(name);
        await Assert.That(properties.Indentation.Left).IsNull().Because(name);
        await Assert.That(properties.Indentation.Right).IsNull().Because(name);
        await Assert.That(properties.Justification!.Val!.InnerText).IsEqualTo("left").Because(name);
        await Assert.That(properties.OuterXml).DoesNotContain("purl.oclc.org").Because(name);
    }
}
