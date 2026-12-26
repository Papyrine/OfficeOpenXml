// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Wordprocessing;

#pragma warning disable 162

namespace OfficeOpenXml.Tests;

/// <summary>
/// Summary description for OpenXmlReaderWriterTest
/// </summary>
public class OpenXmlReaderWriterTest : OpenXmlDomTestBase
{
    #region Writer Test ...

    [Test]
    public Task WriteStartDocumentTest() => TestWriteStartDocument(wConstrWithPart, WriteStartD, null);

    [Test]
    public Task WriteStartDocumentWithStandalone() => TestWriteStartDocument(wConstrWithPartEnc, WriteStartD, true);

    [Test]
    public void WriteStartDocumentMultiple()
    {
        using var stream = new MemoryStream();
        using var newDoc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        var part = newDoc.AddMainDocumentPart();

        using var writer = pWCosntrWithPart(part);
        writer.WriteStartDocument();
        Assert.ThrowsExactly<InvalidOperationException>(writer.WriteStartDocument);
    }

    [Test]
    public void WriteStartDocumentOtherPlace()
    {
        using var stream = new MemoryStream();
        using var newDoc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        var part = newDoc.AddMainDocumentPart();
        var p = new Paragraph(new Run(new Text("test")))
        {
            RsidParagraphAddition = "00000000",
            RsidRunAdditionDefault = "00B27B3B"
        };

        using var writer = pWCosntrWithPart(part);
        writer.WriteElement(p);
        Assert.ThrowsExactly<InvalidOperationException>(writer.WriteStartDocument);
    }

    [Test]
    public async Task WriteStartElementWithOpenXmlReaderAttr()
    {
        var p = new Paragraph(new Run(new Text("test")))
        {
            RsidParagraphAddition = "00000000",
            RsidRunAdditionDefault = "00B27B3B"
        };

        using var reader = OpenXmlReader.Create(p);
        reader.Read();

        await TestWriteStartElement(WriteStartE, reader, GetTestAttributes().ToList(), null);
    }

    [Test]
    public async Task WriteStartElementWithOpenXmlReader()
    {
        var p = new Paragraph(new Run(new Text("test")))
        {
            RsidParagraphAddition = "00000000",
            RsidRunAdditionDefault = "00B27B3B"
        };

        using var reader = OpenXmlReader.Create(p);
        reader.Read();

        await TestWriteStartElement(WriteStartE, reader, null, null);
    }

    [Test]
    public async Task WriteStartElementWithEndElementReader()
    {
        var p = new Paragraph(new Run(new Text("test")))
        {
            RsidParagraphAddition = "00000000",
            RsidRunAdditionDefault = "00B27B3B"
        };

        using var reader = OpenXmlReader.Create(p);
        reader.Read();
        reader.LoadCurrentElement();

        await Assert.ThrowsExactlyAsync<ArgumentOutOfRangeException>(() => TestWriteStartElement(WriteStartE, reader, null, null));
    }

    [Test]
    public Task WriteStartElementWithOpenXmlElementAttr()
    {
        var p = new Paragraph(new Run(new Text("test")))
        {
            RsidParagraphAddition = "00000000",
            RsidRunAdditionDefault = "00B27B3B"
        };

        return TestWriteStartElement(WriteStartE, p, GetTestAttributes().ToList(), null);
    }

    [Test]
    public Task WriteStartElementWithOpenXmlElement()
    {
        var p = new Paragraph(new Run(new Text("test")))
        {
            RsidParagraphAddition = "00000000",
            RsidRunAdditionDefault = "00B27B3B"
        };

        return TestWriteStartElement(WriteStartE, p, null, null);
    }

    [Test]
    public async Task WriteStringAndEndElement()
    {
        using var stream = new MemoryStream();
        using var newDoc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        var t = new Text();
        var part = newDoc.AddMainDocumentPart();

        using (var writer = wConstrWithPart(part))
        {
            writer.WriteStartElement(t);
            writer.WriteString("test");
            writer.WriteEndElement();
        }

        using var reader = XmlReader.Create(part.GetStream());
        await Assert.That(reader.Read()).IsTrue();
        await Assert.That(reader.Read()).IsTrue();
        await Assert.That(reader.Read()).IsTrue();
        await Assert.That(reader.Value).IsEqualTo("test");

        await Assert.That(reader.Read()).IsTrue();
        await Assert.That(reader.NodeType).IsEqualTo(XmlNodeType.EndElement);
        await Assert.That(reader.LocalName).IsEqualTo(t.LocalName);
    }

    [Test]
    public void WriteEndElementWithoutStart()
    {
        using var stream = new MemoryStream();
        using var newDoc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        var part = newDoc.AddMainDocumentPart();

        using var writer = wConstrWithPart(part);
        Assert.ThrowsExactly<InvalidOperationException>(writer.WriteEndElement);
    }

    // Comment out as the result of bug 2352836
    [Test]
    public void WriteStringWithNonLeafText()
    {
        using var stream = new MemoryStream();
        using var newDoc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        var p = new Paragraph
        {
            RsidParagraphAddition = "00000000",
            RsidRunAdditionDefault = "00B27B3B"
        };
        var part = newDoc.AddMainDocumentPart();

        using var writer = wConstrWithPart(part);
        writer.WriteStartElement(p);
        Assert.ThrowsExactly<InvalidOperationException>(() => writer.WriteString("test"));
    }

    [Test]
    public async Task WriteElement()
    {
        using var stream = new MemoryStream();
        using var newDoc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        var p = new Paragraph(new Run(new Text("test")))
        {
            RsidParagraphAddition = "00000000",
            RsidRunAdditionDefault = "00B27B3B"
        };
        var part = newDoc.AddMainDocumentPart();
        var writer = wConstrWithPart(part);

        writer.WriteElement(p);
        writer.Close();

        XElement xEle;
        using (var partStream = part.GetStream())
        using (var reader = XmlReader.Create(partStream))
        {
            xEle = XElement.Load(reader);
        }

        await VerifyEqual(xEle, p, part);
    }

    [Test]
    public async Task WriteStartElementWithMisc()
    {
        var node = new OpenXmlMiscNode(XmlNodeType.Comment);
        using var miscReader = OpenXmlReader.Create(node, true);
        await Assert.That(miscReader.Read()).IsTrue();
        await Assert.ThrowsExactlyAsync<ArgumentOutOfRangeException>(() => TestWriteStartElement(WriteStartE, miscReader, null, null));
    }

    static async Task TestWriteStartDocument(ConstrWriter writerConstr, WriteStartDoc write, bool? standalone)
    {
        using var stream = new MemoryStream();
        using var newDoc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        var part = newDoc.AddMainDocumentPart();

        using (var writer = writerConstr(part))
        {
            write(writer, standalone);
        }

        await VerifyDocumentStart(part, standalone);
    }

    static async Task VerifyDocumentStart(OpenXmlPart part, bool? standalone)
    {
        var reader = XmlReader.Create(part.GetStream());
        reader.Read();

        await Assert.That(reader.NodeType).IsEqualTo(XmlNodeType.XmlDeclaration);
        await Assert.That(reader.GetAttribute("version")).IsEqualTo("1.0");

        var standaloneValue = reader.GetAttribute("standalone");

        if (standalone.HasValue)
        {
            await Assert.That(standaloneValue!.Equals(standalone.Value ? "yes" : "no", StringComparison.OrdinalIgnoreCase)).IsTrue().Because($"expected: {(standalone.Value ? "yes" : "no")} <> actual: {standaloneValue}");
        }
        else
        {
            await Assert.That(standaloneValue is null).IsTrue().Because($"expected: null <> actual: {standaloneValue}");
        }
    }

    static void WriteStartD(OpenXmlWriter writer, bool? standalone)
    {
        if (standalone.HasValue)
        {
            writer.WriteStartDocument(standalone.Value);
        }
        else
        {
            writer.WriteStartDocument();
        }
    }

    static void WriteStartE(OpenXmlWriter writer, object writeSource, IEnumerable<OpenXmlAttribute>? attributes, IEnumerable<KeyValuePair<string, string>>? namespaceDeclarations)
    {
        if (writeSource is OpenXmlReader && attributes is null)
        {
            writer.WriteStartElement((OpenXmlReader) writeSource);
        }
        else if (writeSource is OpenXmlReader && attributes is not null && namespaceDeclarations is null)
        {
            writer.WriteStartElement((OpenXmlReader) writeSource, attributes);
        }
        else if (writeSource is OpenXmlReader && attributes is not null && namespaceDeclarations is not null)
        {
            writer.WriteStartElement((OpenXmlReader) writeSource, attributes, namespaceDeclarations);
        }
        else if (writeSource is OpenXmlElement && attributes is null)
        {
            writer.WriteStartElement((OpenXmlElement) writeSource);
        }
        else if (writeSource is OpenXmlElement && attributes is not null && namespaceDeclarations is null)
        {
            writer.WriteStartElement((OpenXmlElement) writeSource, attributes);
        }
        else if (writeSource is OpenXmlElement && attributes is not null && namespaceDeclarations is not null)
        {
            writer.WriteStartElement((OpenXmlElement) writeSource, attributes);
        }
    }

    static async Task TestWriteStartElement(WriteStartEle write, object writeSource, ICollection<OpenXmlAttribute>? attributes, ICollection<KeyValuePair<string, string>>? namespaceDeclarations)
    {
        using var ms = new MemoryStream();
        using var newDoc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document);
        var part = newDoc.AddMainDocumentPart();

        using (var stream = part.GetStream())
        using (var writer = OpenXmlWriter.Create(stream))
        {
            write(writer, writeSource, attributes, namespaceDeclarations);
        }

        await VerifyStartElement(part, writeSource, attributes, namespaceDeclarations);
    }

    static IEnumerable<OpenXmlAttribute> GetTestAttributes()
    {
        for (var i = 0; i < 5; i++)
        {
            yield return new("c", "test" + i, string.Empty, i.ToString());
        }
    }

    static async Task VerifyStartElement(OpenXmlPart part, object writeSource, IEnumerable<OpenXmlAttribute>? attributes, IEnumerable<KeyValuePair<string, string>>? namespaceDeclarations)
    {
        using var stream = part.GetStream();
        using var xmlReader = XmlReader.Create(stream);
        xmlReader.Read();
        xmlReader.Read();

        await Assert.That(xmlReader.IsStartElement()).IsTrue().Because("Expected: True <> Actual: False");

        if (writeSource is OpenXmlReader)
        {
            var oReader = writeSource as OpenXmlReader;
            await Assert.That(xmlReader.LocalName).IsEqualTo(oReader!.LocalName);

            if (attributes is not null)
            {
                foreach (var attr in attributes)
                {
                    await Assert.That(xmlReader.GetAttribute(attr.LocalName, attr.NamespaceUri)).IsEqualTo(attr.Value);
                }
            }
            else
            {
                foreach (var attr in oReader.Attributes)
                {
                    await Assert.That(xmlReader.GetAttribute(attr.LocalName, attr.NamespaceUri)).IsEqualTo(attr.Value);
                }
            }

            if (namespaceDeclarations is not null)
            {
                foreach (var ns in namespaceDeclarations)
                {
                    await Assert.That(xmlReader.GetAttribute($"xmlns:{ns.Key}")).IsEqualTo(ns.Value);
                }
            }
            else
            {
                foreach (var ns in oReader.NamespaceDeclarations)
                {
                    await Assert.That(xmlReader.GetAttribute($"xmlns:{ns.Key}")).IsEqualTo(ns.Value);
                }
            }
        }
        else if (writeSource is OpenXmlElement element)
        {
            await Assert.That(xmlReader.LocalName).IsEqualTo(element!.LocalName);

            if (attributes is not null)
            {
                foreach (var attr in attributes)
                {
                    await Assert.That(xmlReader.GetAttribute(attr.LocalName, attr.NamespaceUri)).IsEqualTo(attr.Value);
                }
            }
            else
            {
                foreach (var attr in element.GetAttributes())
                {
                    await Assert.That(xmlReader.GetAttribute(attr.LocalName, attr.NamespaceUri)).IsEqualTo(attr.Value);
                }
            }

            if (namespaceDeclarations is not null)
            {
                foreach (var ns in namespaceDeclarations)
                {
                    await Assert.That(xmlReader.GetAttribute($"xmlns:{ns.Key}")).IsEqualTo(ns.Value);
                }
            }
            else
            {
                foreach (var ns in element.NamespaceDeclarations)
                {
                    await Assert.That(xmlReader.GetAttribute($"xmlns:{ns.Key}")).IsEqualTo(ns.Value);
                }
            }
        }
    }

    #region Writer Construction ...

    ConstrWriter wConstrWithPart = OpenXmlWriter.Create;

    ConstrWriter wConstrWithPartEnc = x => OpenXmlWriter.Create(x, Encoding.UTF8);

    ConstrWriter pWCosntrWithPart = x => new OpenXmlPartWriter(x);

    #endregion

    #endregion

    #region Help Methods ...

    delegate OpenXmlWriter ConstrWriter(OpenXmlPart part);

    delegate void WriteStartDoc(OpenXmlWriter writer, bool? standalone);

    delegate void WriteStartEle(OpenXmlWriter writer, object writeSource, IEnumerable<OpenXmlAttribute>? attributes, IEnumerable<KeyValuePair<string, string>>? namespaceDeclarations);

    #endregion

    [Test]
    public void Bug247883()
    {
        using var stream0 = TestAssets.GetStream(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd, true);
        using var stream1 = TestAssets.GetStream(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AutoSpaceDE, true);
        using var word0 = WordprocessingDocument.Open(stream0, true);
        using var word1 = WordprocessingDocument.Open(stream1, true);
        var doc = word0.MainDocumentPart!.Document;
        doc!.Load(word1.MainDocumentPart!);
        doc.Save();
    }

    [Test]
    public async Task ReadMiscNode()
    {
        var body = new Body(new Paragraph(new ParagraphProperties(), new Run(new Text("test"))));
        body.PrependChild(new OpenXmlMiscNode(XmlNodeType.Comment, "<!-- start body -->"));

        using var reader = OpenXmlReader.Create(body, true);
        await Assert.That(reader.Read()).IsTrue();
        await Assert.That(reader.Read()).IsTrue();
        await Assert.That(reader.IsMiscNode).IsTrue();
    }

    [Test]
    public void ObjectDisposedThrowsOnReaderDispose()
    {
        var partreader = OpenXmlReader.Create(new Document(), false);
        partreader.Dispose();
        Assert.ThrowsExactly<ObjectDisposedException>(() => _ = partreader.ReadMiscNodes);
    }

    [Test]
    public void Bug253893_Write2Declaration()
    {
        using var stream = new MemoryStream();
        using var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

        var mainpart = doc.AddMainDocumentPart();

        var writer = OpenXmlWriter.Create(mainpart);

        var miscnode = new OpenXmlMiscNode(XmlNodeType.XmlDeclaration, """<?xml version="1.0" encoding="utf-8"?>""");

        writer.WriteStartDocument();

        writer.WriteElement(miscnode);

        writer.Close();
    }
}
