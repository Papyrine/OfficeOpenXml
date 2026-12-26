// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests;

/// <summary>
/// This is a test class for OpenXmlPartWriterTest and is intended
/// to contain all OpenXmlPartWriterTest Unit Tests
/// </summary>
public class OpenXmlWriterTest
{
    /// <summary>
    /// A test for WriteString
    /// </summary>
    [Test]
    public void WriteStringTest()
    {
        using (var memStream = new MemoryStream())
        using (var target = new OpenXmlPartWriter(memStream))
        {
            var text = "abc";
            target.WriteStartDocument();
            target.WriteStartElement(new Run());

            target.WriteStartElement(new Text());
            target.WriteString(text);
            target.WriteEndElement();

            var textElement = new Text();
            textElement.Space = new();
            textElement.Space.Value = SpaceProcessingModeValues.Preserve;
            target.WriteStartElement(new Text(), textElement.GetAttributes());
            target.WriteString(text);
            target.WriteString(text);
            target.WriteEndElement();

            var run = new Run(new Text("111"), new Text("222"));
            using (var reader = OpenXmlReader.Create(run))
            {
                reader.Read();
                reader.Read();
                target.WriteStartElement(reader);
                target.WriteString(reader.GetText());
                reader.Read();
                target.WriteEndElement();

                reader.Read();
                target.WriteStartElement(reader, textElement.GetAttributes());
                target.WriteString(reader.GetText());
                target.WriteString(text);
                reader.Read();
                target.WriteEndElement();

                reader.Close();
            }

            target.Close();
        }
    }

    /// <summary>
    /// A test for WriteString
    /// </summary>
    [Test]
    public void WriteStringExceptionTest()
    {
        using (var memStream = new MemoryStream())
        using (var target = new OpenXmlPartWriter(memStream))
        {
            var text = "abc";
            target.WriteStartDocument();
            target.WriteStartElement(new Run());

            target.WriteStartElement(new RunProperties());
            Assert.ThrowsExactly<InvalidOperationException>(() =>
            {
                target.WriteString(text); // exception
            });
        }
    }

    /// <summary>
    /// A test for WriteString
    /// </summary>
    [Test]
    public void WriteStringExceptionTest2()
    {
        using (var memStream = new MemoryStream())
        using (var target = new OpenXmlPartWriter(memStream))
        {
            var text = "abc";
            target.WriteStartDocument();
            target.WriteStartElement(new Run());

            var textElement = new Text();
            textElement.Space = SpaceProcessingModeValues.Preserve;
            target.WriteStartElement(new RunProperties(), textElement.GetAttributes());
            Assert.ThrowsExactly<InvalidOperationException>(() =>
            {
                target.WriteString(text); // exception
            });
        }
    }

    /// <summary>
    /// A test for WriteString
    /// </summary>
    [Test]
    public void WriteStringExceptionTest3()
    {
        using (var memStream = new MemoryStream())
        using (var target = new OpenXmlPartWriter(memStream))
        {
            var text = "abc";
            target.WriteStartDocument();
            target.WriteStartElement(new Run());

            var textElement = new Text();
            textElement.Space = SpaceProcessingModeValues.Preserve;
            target.WriteStartElement(new Text());
            target.WriteString(text);
            target.WriteEndElement();
            Assert.ThrowsExactly<InvalidOperationException>(() =>
            {
                target.WriteString(text); // exception
            });
        }
    }

    /// <summary>
    /// A test for WriteString
    /// </summary>
    [Test]
    public void WriteStringExceptionTest4()
    {
        using (var memStream = new MemoryStream())
        using (var target = new OpenXmlPartWriter(memStream))
        {
            var text = "abc";
            target.WriteStartDocument();
            target.WriteStartElement(new Run());

            var run = new Run(new Text("111"), new Text("222"));
            using (var reader = OpenXmlReader.Create(run))
            {
                reader.Read();
                reader.Read();
                target.WriteStartElement(reader);
                target.WriteString(reader.GetText());
                reader.Read();
                target.WriteEndElement();
                Assert.ThrowsExactly<InvalidOperationException>(() =>
                {
                    target.WriteString(text); // exception
                });

                reader.Close();
            }
        }
    }

    /// <summary>
    /// A test for WriteString
    /// </summary>
    [Test]
    public void WriteStringExceptionTest5()
    {
        using (var memStream = new MemoryStream())
        using (var target = new OpenXmlPartWriter(memStream))
        {
            var text = "abc";
            target.WriteStartDocument();
            target.WriteStartElement(new Run());

            var run = new Run(new RunProperties(), new Text("222"));
            using (var reader = OpenXmlReader.Create(run))
            {
                reader.Read();
                reader.Read();
                target.WriteStartElement(reader);
                Assert.ThrowsExactly<InvalidOperationException>(() =>
                {
                    target.WriteString(text); // exception
                });
                reader.Read();
                target.WriteEndElement();
            }
        }
    }

    /// <summary>
    /// A test for WriteString
    /// </summary>
    [Test]
    public void WriteStringExceptionTest6()
    {
        using (var memStream = new MemoryStream())
        using (var target = new OpenXmlPartWriter(memStream))
        {
            var text = "abc";
            target.WriteStartDocument();
            target.WriteStartElement(new Run());

            var textElement = new Text();
            textElement.Space = SpaceProcessingModeValues.Preserve;
            target.WriteStartElement(new RunProperties(), textElement.GetAttributes());
            target.WriteEndElement();
            target.Close();
            Assert.ThrowsExactly<InvalidOperationException>(() =>
            {
                target.WriteString(text); // exception
            });
        }
    }

    /// <summary>
    /// A test for WriteString
    /// </summary>
    [Test]
    public void WriteStringExceptionTest7()
    {
        using (var memStream = new MemoryStream())
        using (var target = new OpenXmlPartWriter(memStream))
        {
            var text = "abc";
            target.WriteStartDocument();

            Assert.ThrowsExactly<InvalidOperationException>(() =>
            {
                target.WriteString(text); // exception
            });
        }
    }

#if NET
    [Test]
    public async Task WriteStartDocumentAsync_ShouldWriteStartDocument()
    {
        // Arrange
        using (var memoryStream = new MemoryStream())
        using (var wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
        {
            var mdp = wpd.AddMainDocumentPart();

            using (var partStream = mdp.GetStream())
            {
                OpenXmlWriter writer = new OpenXmlPartWriter(
                    partStream,
                    new OpenXmlPartWriterSettings
                    {
                        Async = true
                    });

                // Act
                await writer.WriteStartDocumentAsync();
                writer.Close();

                // Assert
                partStream.Position = 0;
                var xml = new StreamReader(partStream).ReadToEnd();
                await Assert.That(xml).IsEqualTo("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
            }
        }
    }

    [Test]
    public async Task WriteStartDocumentAsync_WithStandalone_ShouldWriteStartDocument()
    {
        // Arrange
        using (var memoryStream = new MemoryStream())
        using (var wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
        {
            var mdp = wpd.AddMainDocumentPart();

            using (var partStream = mdp.GetStream())
            {
                OpenXmlWriter writer = new OpenXmlPartWriter(
                    partStream,
                    new OpenXmlPartWriterSettings
                    {
                        Async = true
                    });

                // Act
                await writer.WriteStartDocumentAsync(true);
                writer.Close();

                // Assert
                partStream.Position = 0;
                var xml = new StreamReader(partStream).ReadToEnd();
                await Assert.That(xml).IsEqualTo("<?xml version=\"1.0\" encoding=\"utf-8\" standalone=\"yes\"?>");
            }
        }
    }

    [Test]
    public async Task WriteStartElementAsync_ShouldWriteStartElement()
    {
        // Arrange
        using (var memoryStream = new MemoryStream())
        using (var wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
        {
            var mdp = wpd.AddMainDocumentPart();

            using (var partStream = mdp.GetStream())
            {
                OpenXmlWriter writer = new OpenXmlPartWriter(
                    partStream,
                    new OpenXmlPartWriterSettings
                    {
                        Async = true
                    });

                // Act
                await writer.WriteStartDocumentAsync();
                await writer.WriteStartElementAsync(new Document());
                await writer.WriteEndElementAsync();
                writer.Close();

                // Assert
                partStream.Position = 0;
                var xml = new StreamReader(partStream).ReadToEnd();
                await Assert.That(xml).IsEqualTo("<?xml version=\"1.0\" encoding=\"utf-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" />");
            }
        }
    }

    [Test]
    public async Task WriteStartElementAsync_ShouldWriteStartElement_With_Attributes()
    {
        // Arrange
        using (var memoryStream = new MemoryStream())
        using (var wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
        {
            var mdp = wpd.AddMainDocumentPart();
            OpenXmlWriter writer = new OpenXmlPartWriter(
                mdp,
                new OpenXmlPartWriterSettings
                {
                    Async = true
                });

            // Act
            await writer.WriteStartDocumentAsync();
            await writer.WriteStartElementAsync(new Document());
            await writer.WriteStartElementAsync(new Body());
            await writer.WriteStartElementAsync(new Paragraph());
            await writer.WriteStartElementAsync(new ParagraphProperties());
            await writer.WriteStartElementAsync(new ParagraphStyleId(), [new("val", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "Normal")]);
            await writer.WriteEndElementAsync();
            await writer.WriteEndElementAsync();
            await writer.WriteEndElementAsync();
            await writer.WriteEndElementAsync();
            await writer.WriteEndElementAsync();
            writer.Close();

            // Assert
            var stream = mdp.GetStream();
            stream.Position = 0;
            var xml = new StreamReader(stream).ReadToEnd();
            await Assert.That(xml).IsEqualTo("<?xml version=\"1.0\" encoding=\"utf-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:pPr><w:pStyle w:val=\"Normal\" /></w:pPr></w:p></w:body></w:document>");
        }
    }

    [Test]
    public async Task WriteElementAsync_ShouldWriteStartElement_With_Attributes_And_Namespaces()
    {
        // Arrange
        using (var memoryStream = new MemoryStream())
        using (var wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
        {
            var mdp = wpd.AddMainDocumentPart();
            OpenXmlWriter writer = new OpenXmlPartWriter(
                mdp,
                new OpenXmlPartWriterSettings
                {
                    Async = true
                });

            // Act
            await writer.WriteStartDocumentAsync();
            await writer.WriteStartElementAsync(new Document());
            await writer.WriteStartElementAsync(new Body());
            await writer.WriteStartElementAsync(new Paragraph());
            await writer.WriteStartElementAsync(new ParagraphProperties());
            await writer.WriteStartElementAsync(new ParagraphStyleId(), [new("val", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "Normal")], [new("q", "http://schemas.openxmlformats.org/fake/namespace")]);
            await writer.WriteEndElementAsync();
            await writer.WriteEndElementAsync();
            await writer.WriteEndElementAsync();
            await writer.WriteEndElementAsync();
            await writer.WriteEndElementAsync();
            writer.Close();

            // Assert
            var stream = mdp.GetStream();
            stream.Position = 0;
            var xml = new StreamReader(stream).ReadToEnd();
            await Assert.That(xml).IsEqualTo("<?xml version=\"1.0\" encoding=\"utf-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:pPr><w:pStyle xmlns:q=\"http://schemas.openxmlformats.org/fake/namespace\" w:val=\"Normal\" /></w:pPr></w:p></w:body></w:document>");
        }
    }

    [Test]
    public async Task WriteEndElementAsync_ShouldWriteEndElement()
    {
        // Arrange
        using (var memoryStream = new MemoryStream())
        using (var wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
        {
            var mdp = wpd.AddMainDocumentPart();
            OpenXmlWriter writer = new OpenXmlPartWriter(
                mdp,
                new OpenXmlPartWriterSettings
                {
                    Async = true
                });

            // Act
            await writer.WriteStartDocumentAsync();
            await writer.WriteStartElementAsync(new Document());
            await writer.WriteElementAsync(new Body());
            await writer.WriteEndElementAsync();
            writer.Close();

            // Assert
            var stream = mdp.GetStream();
            stream.Position = 0;
            var xml = new StreamReader(stream).ReadToEnd();
            await Assert.That(xml).IsEqualTo("<?xml version=\"1.0\" encoding=\"utf-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body /></w:document>");
        }
    }

    [Test]
    public async Task WriteElementAsync_ShouldWriteSelfClosingElement()
    {
        // Arrange
        using (var memoryStream = new MemoryStream())
        using (var wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
        {
            var mdp = wpd.AddMainDocumentPart();
            OpenXmlWriter writer = new OpenXmlPartWriter(
                mdp,
                new OpenXmlPartWriterSettings
                {
                    Async = true
                });

            // Act
            await writer.WriteStartDocumentAsync();
            await writer.WriteElementAsync(new Document());
            writer.Close();

            // Assert
            var stream = mdp.GetStream();
            stream.Position = 0;
            var xml = new StreamReader(stream).ReadToEnd();
            await Assert.That(xml).IsEqualTo("<?xml version=\"1.0\" encoding=\"utf-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" />");
        }
    }

    [Test]
    public async Task WriteStringAsync_ShouldWriteString()
    {
        // Arrange
        using (var memoryStream = new MemoryStream())
        using (var wpd = WordprocessingDocument.Create(memoryStream, WordprocessingDocumentType.Document))
        {
            var mdp = wpd.AddMainDocumentPart();
            OpenXmlWriter writer = new OpenXmlPartWriter(
                mdp,
                new OpenXmlPartWriterSettings
                {
                    Async = true
                });
            var txt = "Well, there's your problem";

            // Act
            await writer.WriteStartDocumentAsync();
            await writer.WriteStartElementAsync(new Body());
            await writer.WriteStartElementAsync(new Paragraph());
            await writer.WriteStartElementAsync(new Run());
            await writer.WriteStartElementAsync(new Text());
            await writer.WriteStringAsync(txt);
            await writer.WriteEndElementAsync();
            await writer.WriteEndElementAsync();
            await writer.WriteEndElementAsync();
            await writer.WriteEndElementAsync();
            writer.Close();

            // Assert
            var stream = mdp.GetStream();
            stream.Position = 0;
            var xml = new StreamReader(stream).ReadToEnd();
            await Assert.That(xml).IsEqualTo("<?xml version=\"1.0\" encoding=\"utf-8\"?><w:body xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:p><w:r><w:t>Well, there's your problem</w:t></w:r></w:p></w:body>");
        }
    }
#endif

    [Test]
    public async Task WriteStartElementWritesTheAttributesThatGetAttributesReturns()
    {
        var paragraph = new Paragraph
        {
            RsidParagraphAddition = "00A1B2C3",
            ParagraphId = "1A2B3C4D",
            MCAttributes = new()
            {
                Ignorable = "w14",
            },
        };
        paragraph.SetAttribute(new("x", "custom", "urn:custom", "value"));

        var actual = WriteStartTag(paragraph);

        await Assert.That(actual).Contains("w:rsidR=\"00A1B2C3\"");
        await Assert.That(actual).Contains("w14:paraId=\"1A2B3C4D\"");
        await Assert.That(actual).Contains("x:custom=\"value\"");
        await Assert.That(actual).Contains("Ignorable=\"w14\"");
        await Assert.That(actual).IsEqualTo(WriteStartTagFromList(paragraph));
    }

    [Test]
    public async Task WriteStartElementWritesAttributesThatWereOnlyLoaded()
    {
        // No value of these attributes was read, so each still only has its text, and writing leaves it at that
        var paragraph = new Paragraph("""<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w:rsidR="00A1B2C3" w14:paraId="1A2B3C4D" other="1" />""");

        var actual = WriteStartTag(paragraph);

        await Assert.That(actual).Contains("w:rsidR=\"00A1B2C3\"");
        await Assert.That(actual).Contains("w14:paraId=\"1A2B3C4D\"");
        await Assert.That(actual).Contains("other=\"1\"");
        await Assert.That(paragraph.ParsedState.Attributes.GetProperty(nameof(Paragraph.RsidParagraphAddition)).RawValue).IsTypeOf<string>();
        await Assert.That(actual).IsEqualTo(WriteStartTagFromList(paragraph));
    }

    [Test]
    public async Task WriteStartElementOfElementsWithoutSchemaAttributes()
    {
        var withoutAny = new Paragraph();
        var onlyOther = new Paragraph();
        onlyOther.SetAttribute(new("x", "custom", "urn:custom", "value"));

        await Assert.That(WriteStartTag(withoutAny)).EndsWith("?><w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" />");
        await Assert.That(WriteStartTag(onlyOther)).Contains("x:custom=\"value\"");
        await Assert.That(WriteStartTag(onlyOther)).IsEqualTo(WriteStartTagFromList(onlyOther));
    }

    static string WriteStartTag(Paragraph paragraph) =>
        Write(_ =>
        {
            _.WriteStartElement(paragraph);
            _.WriteEndElement();
        });

    // The overload that is given the attributes writes each of them from the list
    static string WriteStartTagFromList(Paragraph paragraph) =>
        Write(_ =>
        {
            _.WriteStartElement(new Paragraph(), paragraph.GetAttributes());
            _.WriteEndElement();
        });

    static string Write(Action<OpenXmlWriter> write)
    {
        using var stream = new MemoryStream();

        using (var writer = OpenXmlWriter.Create(stream))
        {
            write(writer);
        }

        return Encoding.UTF8.GetString(stream.ToArray());
    }
}
