// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests
{
    /// <summary>
    /// This is a test class for OpenXmlReaderTest and is intended
    /// to contain all OpenXmlReaderTest Unit Tests
    /// </summary>
    public class OpenXmlReaderTest
    {
        /// <summary>
        /// A test for OpenXmlDomReader
        /// </summary>
        [Test]
        public async Task DomReaderBasicTest()
        {
            var moved = false;
            var paragraphOuterXml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
            var para = new Paragraph(paragraphOuterXml);

            var targetReader = OpenXmlReader.Create(para);
            targetReader.Read();

            await TestReaderOnParagraph(targetReader);

            moved = targetReader.Read(); // should be false

            await Assert.That(moved).IsFalse();
            await Assert.That(targetReader.EOF).IsTrue();
            await Assert.That(string.IsNullOrEmpty(targetReader.GetText())).IsTrue();

            targetReader.Close();

            targetReader = OpenXmlReader.Create(para);
            targetReader.Read();

            moved = targetReader.ReadFirstChild(); // read to <w:r>

            var element = targetReader.LoadCurrentElement();

            // at the end of the run
            await Assert.That(targetReader.EOF).IsFalse();
            await Assert.That(targetReader.Attributes).IsNotNull();
            await Assert.That(targetReader.Attributes).IsEmpty();
            await Assert.That(targetReader.HasAttributes).IsFalse();
            await Assert.That(targetReader.IsStartElement).IsFalse();
            await Assert.That(targetReader.IsEndElement).IsTrue();
            await Assert.That(targetReader.IsMiscNode).IsFalse();
            await Assert.That(targetReader.ElementType).IsEqualTo(typeof(Run));
            await Assert.That(string.IsNullOrEmpty(targetReader.GetText())).IsTrue();
            await Assert.That(targetReader.GetLineInfo().HasLineInfo()).IsFalse();

            // loaded element is Run
            await Assert.That(element).IsNotNull();
            await Assert.That(element).IsTypeOf<Run>();

            var run = (Run)element;
            await Assert.That((run.FirstChild as Text).Text).IsEqualTo("Run Text.");
            await Assert.That((run.LastChild as Text).Text).IsEqualTo("Run 2.");

            targetReader.Close();
        }

        /// <summary>
        /// A test for OpenXmlDomReader operations on root element.
        /// </summary>
        [Test]
        public async Task DomReaderRootCaseTest()
        {
            var body = new Body(new Paragraph(new ParagraphProperties(), new Run(new Text("test"))));

            // ======== new test with a new reader ========
            using (var reader = OpenXmlReader.Create(body))
            {
                await Assert.That(reader.EOF).IsFalse();

                var moved = reader.Read();
                await Assert.That(moved).IsTrue();
                await Assert.That(reader.EOF).IsFalse();
                await Assert.That(reader.Depth).IsEqualTo(0);
                await Assert.That(reader.IsStartElement).IsTrue();
                await Assert.That(reader.IsEndElement).IsFalse();
                await Assert.That(reader.IsMiscNode).IsFalse();

                // ReadNextSibling on root start
                moved = reader.ReadNextSibling();
                await Assert.That(moved).IsFalse();
                await Assert.That(reader.EOF).IsTrue();
            }

            // ======== new test with a new reader ========
            using (var reader = OpenXmlReader.Create(body))
            {
                await Assert.That(reader.EOF).IsFalse();

                var moved = reader.Read();
                moved = reader.ReadFirstChild();
                await Assert.That(moved).IsTrue();
                await Assert.That(reader.IsStartElement).IsTrue();
                await Assert.That(reader.IsEndElement).IsFalse();
                await Assert.That(reader.IsMiscNode).IsFalse();
                await Assert.That(reader.EOF).IsFalse();
                await Assert.That(reader.Depth).IsEqualTo(1);
                await Assert.That(reader.LocalName).IsEqualTo("p");

                moved = reader.ReadNextSibling();
                await Assert.That(moved).IsFalse(); // no more sibling
                await Assert.That(reader.IsEndElement).IsTrue(); // should on Body end now.
                await Assert.That(reader.IsStartElement).IsFalse();
                await Assert.That(reader.IsMiscNode).IsFalse();
                await Assert.That(reader.EOF).IsFalse();
                await Assert.That(reader.Depth).IsEqualTo(0);
                await Assert.That(reader.LocalName).IsEqualTo("body");

                // ReadNextSibling on root end
                moved = reader.ReadNextSibling();
                await Assert.That(moved).IsFalse();
                await Assert.That(reader.EOF).IsTrue(); // should be EOF now.
            }

            // ======== new test with a new reader ========
            using (var reader = OpenXmlReader.Create(body))
            {
                await Assert.That(reader.EOF).IsFalse();

                var moved = reader.Read();

                // bug #248145
                // call Skip on root start
                reader.Skip();
                await Assert.That(reader.EOF).IsTrue();
            }

            // ======== new test with a new reader ========
            using (var reader = OpenXmlReader.Create(body))
            {
                await Assert.That(reader.EOF).IsFalse();

                var moved = reader.Read();
                moved = reader.ReadFirstChild();

                reader.Skip();
                await Assert.That(reader.IsEndElement).IsTrue(); // should on Body end now.
                await Assert.That(reader.IsStartElement).IsFalse();
                await Assert.That(reader.IsMiscNode).IsFalse();
                await Assert.That(reader.EOF).IsFalse();
                await Assert.That(reader.Depth).IsEqualTo(0);
                await Assert.That(reader.LocalName).IsEqualTo("body");

                // call Skip on root end
                reader.Skip();
                await Assert.That(reader.EOF).IsTrue();
            }

            // ======== new test with a new reader ========
            using (var reader = OpenXmlReader.Create(body))
            {
                await Assert.That(reader.EOF).IsFalse();

                var moved = reader.Read();
                moved = reader.ReadFirstChild();

                reader.Skip();

                // call Read on root end
                moved = reader.Read();
                await Assert.That(moved).IsFalse();
                await Assert.That(reader.EOF).IsTrue();

                // additional operations should return false.
                moved = reader.Read();
                await Assert.That(moved).IsFalse();

                moved = reader.ReadFirstChild();
                await Assert.That(moved).IsFalse();

                moved = reader.ReadNextSibling();
                await Assert.That(moved).IsFalse();

                reader.Skip();
            }
        }

        /// <summary>
        /// A test for OpenXmlDomReader on misc node
        /// </summary>
        [Test]
        public async Task DomReaderMiscNodeTest()
        {
            var body = new Body(new Paragraph(new ParagraphProperties(), new Run(new Text("test"))));
            body.PrependChild(new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- start body -->"));

            // ======== new test with a new reader ========
            using (var reader = OpenXmlReader.Create(body, true)) // read misc node
            {
                await Assert.That(reader.EOF).IsFalse();

                var moved = reader.Read();
                await Assert.That(moved).IsTrue();
                await Assert.That(reader.EOF).IsFalse();
                await Assert.That(reader.Depth).IsEqualTo(0);
                await Assert.That(reader.IsStartElement).IsTrue();
                await Assert.That(reader.IsEndElement).IsFalse();
                await Assert.That(reader.IsMiscNode).IsFalse();
                await Assert.That(reader.LocalName).IsEqualTo("body");

                moved = reader.Read();
                await Assert.That(moved).IsTrue();
                await Assert.That(reader.EOF).IsFalse();
                await Assert.That(reader.Depth).IsEqualTo(1);
                await Assert.That(reader.IsStartElement).IsFalse();
                await Assert.That(reader.IsEndElement).IsFalse();
                await Assert.That(reader.IsMiscNode).IsTrue();
                await Assert.That(reader.LocalName).IsEqualTo("#comment");

                await Assert.That(reader.Prefix).IsEqualTo(string.Empty);
                await Assert.That(reader.NamespaceUri).IsEqualTo(string.Empty);
            }

            // test case: for ReadFirstChild
            using (var reader = OpenXmlReader.Create(body, true)) // read misc nodes
            {
                await Assert.That(reader.EOF).IsFalse();

                var moved = reader.Read();
                await Assert.That(reader.EOF).IsFalse();

                moved = reader.ReadFirstChild();
                await Assert.That(moved).IsTrue();
                await Assert.That(reader.EOF).IsFalse();
                await Assert.That(reader.Depth).IsEqualTo(1);
                await Assert.That(reader.IsStartElement).IsFalse();
                await Assert.That(reader.IsEndElement).IsFalse();
                await Assert.That(reader.IsMiscNode).IsTrue();
                await Assert.That(reader.LocalName).IsEqualTo("#comment");

                await Assert.That(reader.Prefix).IsEqualTo(string.Empty);
                await Assert.That(reader.NamespaceUri).IsEqualTo(string.Empty);
            }

            var miscNode = body.RemoveChild(body.FirstChild);
            body.AppendChild(miscNode);

            using (var reader = OpenXmlReader.Create(body, true)) // read misc nodes
            {
                await Assert.That(reader.EOF).IsFalse();

                var moved = reader.Read();
                await Assert.That(reader.EOF).IsFalse();

                moved = reader.ReadFirstChild();
                reader.Skip();

                await Assert.That(moved).IsTrue();
                await Assert.That(reader.EOF).IsFalse();
                await Assert.That(reader.Depth).IsEqualTo(1);
                await Assert.That(reader.IsStartElement).IsFalse();
                await Assert.That(reader.IsEndElement).IsFalse();
                await Assert.That(reader.IsMiscNode).IsTrue();

                await Assert.That(reader.Prefix).IsEqualTo(string.Empty);
                await Assert.That(reader.NamespaceUri).IsEqualTo(string.Empty);
            }

            // test case: root element is misc node
            using (var reader = OpenXmlReader.Create(new OpenXmlMiscNode(System.Xml.XmlNodeType.ProcessingInstruction, "<?pi test?>"), true))
            {
                var moved = reader.Read();
                await Assert.That(moved).IsTrue();
                await Assert.That(reader.EOF).IsFalse();
                await Assert.That(reader.Depth).IsEqualTo(0);
                await Assert.That(reader.IsStartElement).IsFalse();
                await Assert.That(reader.IsEndElement).IsFalse();
                await Assert.That(reader.IsMiscNode).IsTrue();
                await Assert.That(reader.LocalName).IsEqualTo("pi");

                await Assert.That(reader.Prefix).IsEqualTo(string.Empty);
                await Assert.That(reader.NamespaceUri).IsEqualTo(string.Empty);

                reader.Close();
            }

            // case bug #253890
            body = new Body(new Paragraph(new ParagraphProperties(), new Run(new Text("test"))));
            miscNode = body.AppendChild(new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- start body -->"));

            using (var reader = OpenXmlReader.Create(body.FirstChild, true))
            {
                var moved = reader.Read();
                await Assert.That(moved).IsTrue();
                await Assert.That(reader.EOF).IsFalse();
                await Assert.That(reader.Depth).IsEqualTo(0);
                await Assert.That(reader.IsStartElement).IsTrue();
                await Assert.That(reader.IsEndElement).IsFalse();
                await Assert.That(reader.IsMiscNode).IsFalse();
                await Assert.That(reader.LocalName).IsEqualTo("p");

                reader.Skip();
                await Assert.That(reader.EOF).IsTrue();

                reader.Close();
            }

            // case bug #253890
            using (var reader = OpenXmlReader.Create(body.FirstChild, true))
            {
                var moved = reader.Read();

                reader.ReadNextSibling();
                await Assert.That(reader.EOF).IsTrue();
            }

            // case bug #253890
            using (var reader = OpenXmlReader.Create(body.FirstChild, true))
            {
                var moved = reader.Read();
                moved = reader.Read();
                moved = reader.ReadNextSibling();
                moved = reader.ReadNextSibling();
                await Assert.That(moved).IsFalse();
                await Assert.That(reader.EOF).IsFalse();
                await Assert.That(reader.Depth).IsEqualTo(0);
                await Assert.That(reader.IsStartElement).IsFalse();
                await Assert.That(reader.IsEndElement).IsTrue();
                await Assert.That(reader.IsMiscNode).IsFalse();
                await Assert.That(reader.LocalName).IsEqualTo("p");

                // call ReadNextSibling() on EndElement
                reader.ReadNextSibling();
                await Assert.That(reader.EOF).IsTrue();
            }
        }

        /// <summary>
        /// A test for OpenXmlPartReader on misc node
        /// </summary>
        [Test]
        public async Task PartReaderMiscNodeTest()
        {
            var partText = "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
                                "<!-- start body -->" +
                                "<w:body>" +
                                    "<w:p w:rsidP=\"001\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>" +
                               "</w:body>" +
                              "</w:document>";

            var utf8Encoding = new UTF8Encoding();
            Stream stream = new MemoryStream(utf8Encoding.GetBytes(partText), false);

            // ======== new test with a new reader ========
            OpenXmlReader reader = new WordprocessingDocumentPartReader(
                stream,
                new()
                {
                    ReadMiscellaneousNodes = true
                }); // read misc nodes
            await Assert.That(reader.EOF).IsFalse();

            var moved = reader.Read();
            await Assert.That(moved).IsTrue();
            await Assert.That(reader.EOF).IsFalse();
            await Assert.That(reader.Depth).IsEqualTo(0);
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.IsEndElement).IsFalse();
            await Assert.That(reader.IsMiscNode).IsFalse();
            await Assert.That(reader.GetLineInfo().HasLineInfo()).IsTrue();
            await Assert.That(reader.GetLineInfo().LineNumber).IsEqualTo(1);
            await Assert.That(reader.GetLineInfo().LinePosition).IsEqualTo(2);

            moved = reader.Read();
            await Assert.That(moved).IsTrue();
            await Assert.That(reader.EOF).IsFalse();
            await Assert.That(reader.Depth).IsEqualTo(1);
            await Assert.That(reader.IsStartElement).IsFalse();
            await Assert.That(reader.IsEndElement).IsFalse();
            await Assert.That(reader.IsMiscNode).IsTrue();
            await Assert.That(reader.GetLineInfo().HasLineInfo()).IsTrue();
            await Assert.That(reader.GetLineInfo().LineNumber).IsEqualTo(1);
            await Assert.That(reader.GetLineInfo().LinePosition).IsEqualTo(88);

            await Assert.That(reader.Prefix).IsEqualTo(string.Empty);
            await Assert.That(reader.NamespaceUri).IsEqualTo(string.Empty);

            reader.Close();
        }

        /// <summary>
        /// A test for OpenXmlPartReader to test the ignoreWhitespace option
        /// </summary>
        [Test]
        [Arguments(true)]
        [Arguments(false)]
        public async Task PartReaderIgnoreWhitespaceTest(bool ignoreWhitespace)
        {
            const string PartText = "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
                "<w:body>" +
                "<w:p w:rsidP=\"001\"><w:r><w:t>  </w:t></w:r></w:p>" +
                "</w:body>" +
                "</w:document>";

            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(PartText), false);

            using var reader = new WordprocessingDocumentPartReader(
                stream,
                new()
                {
                    ReadMiscellaneousNodes = false,
                    IgnoreWhitespace = ignoreWhitespace
                });
            await Assert.That(reader.EOF).IsFalse();

            reader.Read();
            await Assert.That(reader.EOF).IsFalse();

            reader.ReadFirstChild();
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Body));
            reader.Read();
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Paragraph));
            reader.Read();
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Run));
            reader.Read();
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Text));
            await Assert.That(reader.GetText() == string.Empty).IsEqualTo(ignoreWhitespace);

            reader.Close();
        }

        /// <summary>
        /// Test that the OpenXmlReader can handle formatted xml.
        /// </summary>
        [Test]
        [Arguments(true)]
        [Arguments(false)]
        public async Task TestIgnoreWhitespaceWithFormattedXml(bool ignoreWhitespace)
        {
            const string PartText = @"
    <w:document xmlns:v=""urn:schemas-microsoft-com:vml"" xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
      <w:body>
        <w:p>
          <w:r>
            <w:t>First Text</w:t>
          </w:r>
        </w:p>
      </w:body>
    </w:document>";

            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(PartText), false);
            using var reader = new WordprocessingDocumentPartReader(
                stream,
                new()
                {
                    ReadMiscellaneousNodes = false,
                    IgnoreWhitespace = ignoreWhitespace
                });
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.EOF).IsFalse();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Document));
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Body));
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Paragraph));
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Run));
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Text));
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Text));
            await Assert.That(reader.IsEndElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Run));
            await Assert.That(reader.IsEndElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Paragraph));
            await Assert.That(reader.IsEndElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Body));
            await Assert.That(reader.IsEndElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Document));
            await Assert.That(reader.IsEndElement).IsTrue();
            await Assert.That(reader.Read()).IsFalse();
            await Assert.That(reader.EOF).IsTrue();

            reader.Close();
        }

        /// <summary>
        /// Test that the OpenXmlReader can handle a whitespace after the last element.
        /// </summary>
        [Test]
        [Arguments(true)]
        [Arguments(false)]
        public async Task TestIgnoreWhitespaceWhitespaceAfterLastElement(bool ignoreWhitespace)
        {
            const string PartText = @"
    <w:document xmlns:v=""urn:schemas-microsoft-com:vml"" xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
      <w:body>
        <w:p>
        </w:p>
      </w:body>
    </w:document> ";

            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(PartText), false);
            using var reader = new WordprocessingDocumentPartReader(
                stream,
                new()
                {
                    ReadMiscellaneousNodes = false,
                    IgnoreWhitespace = ignoreWhitespace
                });
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.EOF).IsFalse();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Document));
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Body));
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Paragraph));
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Paragraph));
            await Assert.That(reader.IsEndElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Body));
            await Assert.That(reader.IsEndElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Document));
            await Assert.That(reader.IsEndElement).IsTrue();
            await Assert.That(reader.Read()).IsFalse();
            await Assert.That(reader.EOF).IsTrue();

            reader.Close();
        }

        /// <summary>
        /// Test that the OpenXmlReader can handle a misc node after the last element.
        /// </summary>
        [Test]
        public async Task TestMiscNodeAfterDocument()
        {
            const string PartText = @"
    <w:document xmlns:v=""urn:schemas-microsoft-com:vml"" xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
      <w:body>
        <w:p>
        </w:p>
      </w:body>
    </w:document> <!--Your comment-->";

            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(PartText), true);
            using var reader = new WordprocessingDocumentPartReader(stream);
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.EOF).IsFalse();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Document));
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Body));
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Paragraph));
            await Assert.That(reader.IsStartElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Paragraph));
            await Assert.That(reader.IsEndElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Body));
            await Assert.That(reader.IsEndElement).IsTrue();
            await Assert.That(reader.Read()).IsTrue();
            await Assert.That(reader.ElementType).IsEqualTo(typeof(Document));
            await Assert.That(reader.IsEndElement).IsTrue();

            // not reading the misc node after the end of the document
            await Assert.That(reader.Read()).IsFalse();
            await Assert.That(reader.EOF).IsTrue();
            reader.Close();
        }

        /// <summary>
        /// A test for OpenXmlPartReader
        /// </summary>
        [Test]
        public async Task PartReaderBasicTest()
        {
            var partText = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                               "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
                               "<w:body>" +
                               "<w:p w:rsidP=\"001\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>" +
                               "<w:p w:rsidP=\"001\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>" +
                               "</w:body>" +
                               "</w:document>";

            var utf8Encoding = new UTF8Encoding();
            Stream stream = new MemoryStream(utf8Encoding.GetBytes(partText), false);

            OpenXmlReader targetReader = new WordprocessingDocumentPartReader(stream);
            targetReader.Read();

            await Assert.That(targetReader.EOF).IsFalse();
            await Assert.That(targetReader.Attributes).IsNotNull();
            await Assert.That(targetReader.Attributes).IsEmpty();
            await Assert.That(targetReader.HasAttributes).IsFalse();
            await Assert.That(targetReader.IsStartElement).IsTrue();
            await Assert.That(targetReader.IsEndElement).IsFalse();
            await Assert.That(targetReader.IsMiscNode).IsFalse();
            await Assert.That(string.IsNullOrEmpty(targetReader.GetText())).IsTrue();
            await Assert.That(targetReader.ElementType).IsEqualTo(typeof(Document));

            targetReader.ReadFirstChild(); // to <w:body>
            targetReader.Read(); // to <w:p>

            await TestReaderOnParagraph(targetReader);

            await Assert.That(targetReader.EOF).IsFalse();
            await Assert.That(targetReader.Attributes).IsNotNull();
            await Assert.That(targetReader.Attributes).IsEmpty();
            await Assert.That(targetReader.HasAttributes).IsFalse();
            await Assert.That(targetReader.IsStartElement).IsFalse();
            await Assert.That(targetReader.IsEndElement).IsTrue();
            await Assert.That(targetReader.IsMiscNode).IsFalse();
            await Assert.That(targetReader.ElementType).IsEqualTo(typeof(Paragraph));
            await Assert.That(string.IsNullOrEmpty(targetReader.GetText())).IsTrue();
            await Assert.That(targetReader.GetLineInfo().HasLineInfo()).IsTrue();
            await Assert.That(targetReader.GetLineInfo().LineNumber).IsEqualTo(1);
            await Assert.That(targetReader.GetLineInfo().LinePosition).IsEqualTo(216);

            targetReader.ReadNextSibling(); // next <w:p>

            var element = targetReader.LoadCurrentElement();

            // at </w:p>
            await Assert.That(targetReader.EOF).IsFalse();
            await Assert.That(targetReader.Attributes).IsNotNull();
            await Assert.That(targetReader.Attributes).IsEmpty();
            await Assert.That(targetReader.HasAttributes).IsFalse();
            await Assert.That(targetReader.IsStartElement).IsFalse();
            await Assert.That(targetReader.IsEndElement).IsTrue();
            await Assert.That(targetReader.IsMiscNode).IsFalse();
            await Assert.That(targetReader.ElementType).IsEqualTo(typeof(Paragraph));
            await Assert.That(string.IsNullOrEmpty(targetReader.GetText())).IsTrue();
            await Assert.That(targetReader.GetLineInfo().LineNumber).IsEqualTo(1);
            await Assert.That(targetReader.GetLineInfo().LinePosition).IsEqualTo(295);

            // loaded element is Run
            await Assert.That(element).IsNotNull();
            await Assert.That(element).IsTypeOf<Paragraph>();

            var run = (Run)element.FirstChild;
            await Assert.That((run.FirstChild as Text).Text).IsEqualTo("Run Text.");
            await Assert.That((run.LastChild as Text).Text).IsEqualTo("Run 2.");

            targetReader.Close();
        }

        /// <summary>
        /// TestReaderOnPragraph.
        /// </summary>
        async Task TestReaderOnParagraph(OpenXmlReader targetReader)
        {
            var moved = false;

            await Assert.That(targetReader.EOF).IsFalse();
            await Assert.That(targetReader.Attributes).IsNotNull();
            await Assert.That(targetReader.Attributes).HasSingleItem();
            await Assert.That(targetReader.HasAttributes).IsTrue();
            await Assert.That(targetReader.IsStartElement).IsTrue();
            await Assert.That(targetReader.IsEndElement).IsFalse();
            await Assert.That(targetReader.IsMiscNode).IsFalse();
            await Assert.That(string.IsNullOrEmpty(targetReader.GetText())).IsTrue();
            await Assert.That(targetReader.ElementType).IsEqualTo(typeof(Paragraph));

            moved = targetReader.Read(); // read to <w:r>

            await Assert.That(moved).IsTrue();
            await Assert.That(targetReader.EOF).IsFalse();
            await Assert.That(targetReader.Attributes).IsNotNull();
            await Assert.That(targetReader.Attributes).IsEmpty();
            await Assert.That(targetReader.HasAttributes).IsFalse();
            await Assert.That(targetReader.IsStartElement).IsTrue();
            await Assert.That(targetReader.IsEndElement).IsFalse();
            await Assert.That(targetReader.IsMiscNode).IsFalse();
            await Assert.That(string.IsNullOrEmpty(targetReader.GetText())).IsTrue();
            await Assert.That(targetReader.ElementType).IsEqualTo(typeof(Run));

            moved = targetReader.ReadFirstChild(); // read to <w:t>

            await Assert.That(moved).IsTrue();
            await Assert.That(targetReader.EOF).IsFalse();
            await Assert.That(targetReader.Attributes).IsNotNull();
            await Assert.That(targetReader.Attributes).IsEmpty();
            await Assert.That(targetReader.HasAttributes).IsFalse();
            await Assert.That(targetReader.IsStartElement).IsTrue();
            await Assert.That(targetReader.IsEndElement).IsFalse();
            await Assert.That(targetReader.IsMiscNode).IsFalse();
            await Assert.That(targetReader.ElementType).IsEqualTo(typeof(Text));
            await Assert.That(string.IsNullOrEmpty(targetReader.GetText())).IsFalse();
            await Assert.That(targetReader.GetText()).IsEqualTo("Run Text.");

            moved = targetReader.Read(); // read to </w:t>

            await Assert.That(moved).IsTrue();
            await Assert.That(targetReader.EOF).IsFalse();
            await Assert.That(targetReader.Attributes).IsNotNull();
            await Assert.That(targetReader.Attributes).IsEmpty();
            await Assert.That(targetReader.HasAttributes).IsFalse();
            await Assert.That(targetReader.IsStartElement).IsFalse();
            await Assert.That(targetReader.IsEndElement).IsTrue();
            await Assert.That(targetReader.IsMiscNode).IsFalse();
            await Assert.That(targetReader.ElementType).IsEqualTo(typeof(Text));
            await Assert.That(string.IsNullOrEmpty(targetReader.GetText())).IsTrue();

            moved = targetReader.ReadNextSibling(); // read to <w:t>

            await Assert.That(moved).IsTrue();
            await Assert.That(targetReader.EOF).IsFalse();
            await Assert.That(targetReader.Attributes).IsNotNull();
            await Assert.That(targetReader.Attributes).IsEmpty();
            await Assert.That(targetReader.HasAttributes).IsFalse();
            await Assert.That(targetReader.IsStartElement).IsTrue();
            await Assert.That(targetReader.IsEndElement).IsFalse();
            await Assert.That(targetReader.IsMiscNode).IsFalse();
            await Assert.That(targetReader.ElementType).IsEqualTo(typeof(Text));
            await Assert.That(string.IsNullOrEmpty(targetReader.GetText())).IsFalse();
            await Assert.That(targetReader.GetText()).IsEqualTo("Run 2.");

            moved = targetReader.ReadNextSibling(); // read to </w:r>, skip the </w:t>

            await Assert.That(moved).IsFalse();
            await Assert.That(targetReader.EOF).IsFalse();
            await Assert.That(targetReader.Attributes).IsNotNull();
            await Assert.That(targetReader.Attributes).IsEmpty();
            await Assert.That(targetReader.HasAttributes).IsFalse();
            await Assert.That(targetReader.IsStartElement).IsFalse();
            await Assert.That(targetReader.IsEndElement).IsTrue();
            await Assert.That(targetReader.IsMiscNode).IsFalse();
            await Assert.That(targetReader.ElementType).IsEqualTo(typeof(Run));
            await Assert.That(string.IsNullOrEmpty(targetReader.GetText())).IsTrue();

            moved = targetReader.Read(); // read to </w:p>

            await Assert.That(moved).IsTrue();
            await Assert.That(targetReader.EOF).IsFalse();
            await Assert.That(targetReader.Attributes).IsNotNull();
            await Assert.That(targetReader.Attributes).IsEmpty();
            await Assert.That(targetReader.HasAttributes).IsFalse();
            await Assert.That(targetReader.IsStartElement).IsFalse();
            await Assert.That(targetReader.IsEndElement).IsTrue();
            await Assert.That(targetReader.IsMiscNode).IsFalse();
            await Assert.That(targetReader.ElementType).IsEqualTo(typeof(Paragraph));
            await Assert.That(string.IsNullOrEmpty(targetReader.GetText())).IsTrue();
        }
    }
}
