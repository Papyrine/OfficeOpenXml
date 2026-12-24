using OfficeOpenXml.Packaging;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests;

/// <summary>
/// Moves the reader of a part and the reader of loaded elements through the same document, which should give the same steps.
/// </summary>
public class ReaderNavigationTests
{
    const string xml =
        """
        <?xml version="1.0" encoding="utf-8"?>
        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
          <w:body>
            <!--first-->
            <w:p w:rsidR="00000001"><w:pPr><w:keepNext/></w:pPr><w:r><w:t>one</w:t></w:r></w:p>
            <!--second-->
            <?target data?>
            <w:p/>
            <mc:AlternateContent>
              <mc:Choice Requires="w14"><w:p><w:r><w:t>choice</w:t></w:r></w:p></mc:Choice>
              <mc:Fallback><w:p/></mc:Fallback>
            </mc:AlternateContent>
            <w:sectPr><w:pgSz w:w="100"/></w:sectPr>
          </w:body>
        </w:document>
        """;

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task Read(bool readMiscNodes) =>
        await Navigate(readMiscNodes, (reader, log) =>
        {
            while (log("Read", reader.Read()))
            {
            }
        });

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task ChildrenAndSiblings(bool readMiscNodes) =>
        await Navigate(readMiscNodes, (reader, log) =>
        {
            reader.Read();
            log("ReadFirstChild", reader.ReadFirstChild());
            log("ReadFirstChild", reader.ReadFirstChild());
            while (log("ReadNextSibling", reader.ReadNextSibling()))
            {
            }

            // At the end of the body, which has nothing beside it
            log("ReadFirstChild", reader.ReadFirstChild());
            log("ReadNextSibling", reader.ReadNextSibling());
            log("Read", reader.Read());
            log("ReadFirstChild", reader.ReadFirstChild());
            log("ReadNextSibling", reader.ReadNextSibling());
        });

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task Skip(bool readMiscNodes) =>
        await Navigate(readMiscNodes, (reader, log) =>
        {
            reader.Read();
            reader.Read();
            reader.Read();
            for (var i = 0; i < 12 && !reader.EOF; i++)
            {
                reader.Skip();
                log("Skip", null);
            }
        });

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task LoadCurrentElement(bool readMiscNodes) =>
        await Navigate(readMiscNodes, (reader, log) =>
        {
            reader.Read();
            reader.Read();
            while (reader.Read())
            {
                // Loads everything below the body
                if (reader.IsStartElement || reader.IsMiscNode)
                {
                    log($"Load {Clean(reader.LoadCurrentElement().OuterXml)}", null);
                }
            }
        });

    [Test]
    public async Task ElementsCanOnlyBeLoadedAtTheirStart()
    {
        using var document = CreateDocument();
        using var reader = OpenXmlReader.Create(document.MainDocumentPart);

        // Before the first element
        Assert.ThrowsExactly<InvalidOperationException>(() => reader.LoadCurrentElement());
        Assert.ThrowsExactly<InvalidOperationException>(() => reader.Skip());
        Assert.ThrowsExactly<InvalidOperationException>(() => reader.ReadFirstChild());

        reader.Read();
        await Assert.That(reader.LoadCurrentElement()).IsTypeOf<Document>();

        // At the end of the one that was loaded
        await Assert.That(reader.IsEndElement).IsTrue();
        Assert.ThrowsExactly<InvalidOperationException>(() => reader.LoadCurrentElement());

        await Assert.That(reader.Read()).IsFalse();
        await Assert.That(reader.EOF).IsTrue();
        Assert.ThrowsExactly<InvalidOperationException>(() => reader.LoadCurrentElement());
    }

    [Test]
    public async Task PartWithoutElements()
    {
        using var document = CreateDocument();
        using (var writer = new StreamWriter(document.MainDocumentPart.GetStream(FileMode.Create)))
        {
            await writer.WriteAsync("<?xml version=\"1.0\"?><!--nothing else-->");
        }

        using var reader = OpenXmlReader.Create(document.MainDocumentPart);

        Assert.ThrowsExactly<System.Xml.XmlException>(() => reader.Read());
    }

    static async Task Navigate(bool readMiscNodes, Action<OpenXmlReader, Func<string, bool?, bool>> navigate)
    {
        using var document = CreateDocument();

        var part = Navigate(OpenXmlReader.Create(document.MainDocumentPart, readMiscNodes, ignoreWhitespace: true), navigate);
        var elements = Navigate(OpenXmlReader.Create(document.MainDocumentPart.Document, readMiscNodes), navigate);

        await Assert.That(elements).IsEqualTo(part);
        await Verify(part);
    }

    static string Navigate(OpenXmlReader reader, Action<OpenXmlReader, Func<string, bool?, bool>> navigate)
    {
        var builder = new StringBuilder();
        using (reader)
        {
            navigate(reader, (step, result) => Log(builder, reader, step, result));
        }

        return builder.ToString();
    }

    static bool Log(StringBuilder builder, OpenXmlReader reader, string step, bool? result)
    {
        builder.Append(step);
        if (result is not null)
        {
            builder.Append($" {result}");
        }

        if (reader.EOF)
        {
            builder.Append(": end of document");
        }
        else
        {
            var kind = reader.IsMiscNode ? "misc" : reader.IsStartElement ? "start" : "end";
            builder.Append($": {new string(' ', reader.Depth * 2)}{kind} {reader.LocalName}");
            if (reader.IsStartElement)
            {
                foreach (var attribute in reader.Attributes)
                {
                    builder.Append($" {attribute.LocalName}={attribute.Value}");
                }

                if (reader.GetText() is { Length: > 0 } text)
                {
                    builder.Append($" '{text}'");
                }
            }
        }

        builder.Append('\n');
        return result ?? false;
    }

    static string Clean(string xml) => System.Text.RegularExpressions.Regex.Replace(xml, " xmlns:\\w+=\"[^\"]*\"", string.Empty);

    static WordprocessingDocument CreateDocument()
    {
        var document = WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
        using var writer = new StreamWriter(document.AddMainDocumentPart().GetStream(FileMode.Create));
        writer.Write(xml);

        return document;
    }
}
