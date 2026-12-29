// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Presentation;
using OfficeOpenXml.Wordprocessing;
using Run = OfficeOpenXml.Wordprocessing.Run;
using Text = OfficeOpenXml.Wordprocessing.Text;

public class OpenXmlPackageTests
{
    // Type of WordprocessingDocuments to be created for unit tests.
    const WordprocessingDocumentType document = WordprocessingDocumentType.Document;

    // The following are some of the content types of AlternativeFormatInputParts.
    // Note that all of those end in "xml" or even "+xml". And note that the content
    // type of AlternativeFormatInputParts containing WordprocessingML documents is
    // identical to the content type of the MainDocumentPart.
    const string xhtmlContentType = "application/xhtml+xml";
    const string xmlContentType = "application/xml";

    const string wordprocessingMlContentType =
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

    // Contents of the application/xhtml+xml altChunk part.
    const string xhtmlString =
        """
        <!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
        <html xmlns="http://www.w3.org/1999/xhtml">
        <head>
          <title>Title of XHTML Document</title>
        </head>
        <body>
          <h1>XHTML Document Heading</h1>
          <p>This is a paragraph.</p>
        </body>
        </html>
        """;

    // Contents of the application/xml altChunk part.
    const string xmlString =
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><root><element>Some text</element></root>""";

    // XML namespace of Flat OPC documents.
    static readonly XNamespace pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";

    // Contents of the WordprocessingML altChunk part.
    static readonly byte[] wordprocessingMlBytes = CreateWordprocessingMLBytes();

    static byte[] CreateWordprocessingMLBytes()
    {
        var stream = new MemoryStream();

        using (var wordDocument = WordprocessingDocument.Create(stream, document))
        {
            var mainDocumentPart = wordDocument.AddMainDocumentPart();
            mainDocumentPart.Document =
                new(
                    new Body(
                        new Paragraph(
                            new Run(
                                new Text("AltChunk Document")))));
        }

        return stream.ToArray();
    }

    static MemoryStream CreateWordprocessingDocumentWithAltChunks()
    {
        var stream = new MemoryStream();

        using (var wordDocument = WordprocessingDocument.Create(stream, document))
        {
            var mainPart = wordDocument.AddMainDocumentPart();
            mainPart.Document =
                new(
                    new Body(
                        CreateWordprocessingMLAltChunk(wordDocument),
                        CreateXhtmlAltChunk(wordDocument),
                        CreateXmlAltChunk(wordDocument)));
        }

        stream.Seek(0, SeekOrigin.Begin);
        return stream;
    }

    static AltChunk CreateWordprocessingMLAltChunk(WordprocessingDocument wordDocument)
    {
        var altChunkId = "BinaryAltChunkId-" + Guid.NewGuid();
        var chunk = wordDocument.MainDocumentPart!.AddAlternativeFormatImportPart(
            AlternativeFormatImportPartType.WordprocessingML, altChunkId);

        using (var stream = chunk.GetStream(FileMode.Create))
        using (var writer = new BinaryWriter(stream))
        {
            writer.Write(wordprocessingMlBytes);
        }

        return new()
        {
            Id = altChunkId
        };
    }

    static AltChunk CreateXhtmlAltChunk(WordprocessingDocument wordDocument) => CreateAltChunkWithXmlContent(wordDocument, AlternativeFormatImportPartType.Xhtml, xhtmlString);

    static AltChunk CreateXmlAltChunk(WordprocessingDocument wordDocument) => CreateAltChunkWithXmlContent(wordDocument, AlternativeFormatImportPartType.Xml, xmlString);

    static AltChunk CreateAltChunkWithXmlContent(
        WordprocessingDocument wordDocument,
        PartTypeInfo partType,
        string xmlContent)
    {
        var altChunkId = "XmlAltChunkId-" + Guid.NewGuid();
        var chunk = wordDocument.MainDocumentPart!.AddAlternativeFormatImportPart(
            partType, altChunkId);

        using (var stream = chunk.GetStream(FileMode.Create))
        using (var writer = new StreamWriter(stream))
        {
            writer.WriteLine(xmlContent);
        }

        return new()
        {
            Id = altChunkId
        };
    }

    static async Task AssertXmlContentEquals(OpenXmlPart part, string expected)
    {
        using var stream = part.GetStream(FileMode.Open);
        using var reader = new StreamReader(stream);
        await Assert.That(reader.ReadToEnd().Trim()).IsEqualTo(expected);
    }

    static async Task AssertBinaryContentEquals(OpenXmlPart part, byte[] expected)
    {
        using var stream = part.GetStream(FileMode.Open);
        var buffer = new byte[stream.Length];
        stream.ReadExactly(buffer);

        await Assert.That(buffer).IsEquivalentTo(expected, CollectionOrdering.Matching);
    }

    [Test]
    public async Task CanRoundTripWordprocessingDocumentWithAltChunks()
    {
        using var stream = CreateWordprocessingDocumentWithAltChunks();
        using var original = WordprocessingDocument.Open(stream, false);
        var flatOpcDocument = original.ToFlatOpcDocument();

        using var roundTripped = WordprocessingDocument.FromFlatOpcDocument(flatOpcDocument);
        var altChunkParts = roundTripped.MainDocumentPart!
            .GetPartsOfType<AlternativeFormatImportPart>()
            .ToList();

        await AssertXmlContentEquals(
            altChunkParts.First(_ => _.ContentType == xhtmlContentType),
            xhtmlString);

        await AssertXmlContentEquals(
            altChunkParts.First(_ => _.ContentType == xmlContentType),
            xmlString);

        await AssertBinaryContentEquals(
            altChunkParts.First(_ => _.ContentType == wordprocessingMlContentType),
            wordprocessingMlBytes);
    }

    [Test]
    public async Task CanTransformWordprocessingDocumentWithAltChunksToFlatOpc()
    {
        using Stream stream = CreateWordprocessingDocumentWithAltChunks();
        using var wordDocument = WordprocessingDocument.Open(stream, false);
        var flatOpcDocument = wordDocument.ToFlatOpcDocument();

        var mainDocumentPart = flatOpcDocument
            .Descendants(pkg + "part")
            .First(_ => _.Attributes(pkg + "name").Any(_ => _.Value == "/word/document.xml"));

        var altChunkParts = flatOpcDocument
            .Descendants(pkg + "part")
            .Where(_ => _.Attributes(pkg + "name").Any(_ => _.Value.Contains("afchunk")))
            .ToList();

        // We want our MainDocumentPart to contain XML data.
        await Assert.That((string?) mainDocumentPart.Attribute(pkg + "contentType")).IsEqualTo(wordprocessingMlContentType);
        await Assert.That(mainDocumentPart.Elements(pkg + "xmlData")).IsNotEmpty();

        // We want to see each one of our AlternativeFormatImportParts.
        await Assert.That(altChunkParts).Contains(_ => (string?) _.Attribute(pkg + "contentType") == xhtmlContentType);
        await Assert.That(altChunkParts).Contains(_ => (string?) _.Attribute(pkg + "contentType") == xmlContentType);
        await Assert.That(altChunkParts).Contains(_ => (string?) _.Attribute(pkg + "contentType") == wordprocessingMlContentType);

        // We want all of our AlternativeFormatImportParts to contain binary data,
        // even though two of them have a content type ending with "+xml".
        foreach (var item in altChunkParts)
        {
            await Assert.That(item.Elements(pkg + "binaryData")).IsNotEmpty();
        }
    }

    static MemoryStream CreatePresentationDocumentWithDataReference()
    {
        var stream = new MemoryStream();

        using (var ppt = PresentationDocument.Create(stream, PresentationDocumentType.Presentation))
        {
            var mainPart = ppt.AddPresentationPart();
            var slide = new Slide();
            var slidePart = mainPart.AddNewPart<SlidePart>();
            var dataPart = new MediaDataPart(ppt.InternalOpenXmlPackage, MediaDataPartType.Mp3);
            var dataPartReferenceRelationship = DataPartReferenceRelationship.Create(slidePart, dataPart, MediaReferenceRelationship.MediaReferenceRelationshipType, "rId2");
            slidePart.AddDataPartReferenceRelationship(dataPartReferenceRelationship);
            slide.Save(slidePart);
            mainPart.Presentation = new(slide);
            mainPart.Presentation.Save();
        }

        stream.Seek(0, SeekOrigin.Begin);
        return stream;
    }

    // This is a regression test case for issue #931
    // Saving a office documents opened using the OpenXML SDK removed data references from the saved document.
    // This lead to invalid documents that couldn't be opened by office.
    [Test]
    public async Task TestDataReferenceRelationshipsAreClonedCorrectly()
    {
        using var stream = CreatePresentationDocumentWithDataReference();
        using var ppt = PresentationDocument.Open(stream, true);
        await Assert.That(ppt.PresentationPart).IsNotNull();
        await Assert.That(ppt.PresentationPart.Presentation).IsNotNull();
        await Assert.That(ppt.PresentationPart.SlideParts).HasSingleItem();
        var slidePart = ppt.PresentationPart.SlideParts.First();
        await Assert.That(slidePart.DataPartReferenceRelationships).IsNotEmpty();
        var clonedStream = new MemoryStream();
        ppt.Clone(clonedStream);
        using var clonedPpt = PresentationDocument.Open(clonedStream, false);
        await Assert.That(clonedPpt.PresentationPart).IsNotNull();
        await Assert.That(clonedPpt.PresentationPart.Presentation).IsNotNull();
        await Assert.That(clonedPpt.PresentationPart.SlideParts).HasSingleItem();
        var clonedSlidePart = clonedPpt.PresentationPart.SlideParts.First();
        await Assert.That(clonedSlidePart.DataPartReferenceRelationships).IsNotEmpty();

        // Additional test for related 1issue #949
        // Verify that the id requested in AddDataPartReferenceRelationship was used.
        var mediaDataPart = new MediaDataPart(ppt.InternalOpenXmlPackage, MediaDataPartType.Mp3);
        var mrr = slidePart.AddMediaReferenceRelationship(mediaDataPart, "rId4");
        await Assert.That(mrr.Id).IsEqualTo("rId4");
    }

    // Regression test for issue #1069
    // Opening a PowerPoint presentation with a 3d model graphic will fail if the Model3dReferenceRelationshipPart doesn't
    //     accept both model/gltf-binary *and* model/gltf.binary MIME types. PowerPoint writes the latter.
    [Test]
    public async Task TestOpenModel3DWrittenByPowerPoint_DotMime()
    {
        using var testFile = GetStream(TestFiles._3DTestDot, false);

        using var presDoc = PresentationDocument.Open(testFile, false);

        await Assert.That(presDoc).IsNotNull();
        await Assert.That(presDoc.PresentationPart).IsNotNull();

        // Check to see that the Model3DReferenceRelationshippart has content type 'model/gltf-binary'
        var presentationPart = presDoc.PresentationPart;
        var slidePart = presentationPart!.GetPartsOfType<SlidePart>().FirstOrDefault();

        await Assert.That(slidePart).IsNotNull();

        var model3DReferenceRelationshipPart = slidePart.Model3DReferenceRelationshipParts.FirstOrDefault();

        await Assert.That(model3DReferenceRelationshipPart).IsNotNull();

        await Assert.That(model3DReferenceRelationshipPart.ContentType).IsEqualTo("model/gltf-binary");
    }

    // Also test the acceptance of model/gltf-binary that the SDK writes.
    [Test]
    public async Task TestOpenModel3DWrittenByPowerPoint_DashMime()
    {
        using var testFile = GetStream(TestFiles._3DTestDash, false);

        using var presDoc = PresentationDocument.Open(testFile, false);

        await Assert.That(presDoc).IsNotNull();

        // Check to see that the Model3DReferenceRelationshippart has content type 'model/gltf-binary'
        var slidePart = presDoc.PresentationPart!.GetPartsOfType<SlidePart>().First();
        var model3DReferenceRelationshipParts = slidePart.Model3DReferenceRelationshipParts;
        var model3DReferenceRelationshipPart = model3DReferenceRelationshipParts.First();

        await Assert.That(model3DReferenceRelationshipPart.ContentType).IsEqualTo("model/gltf-binary");
    }

    // When opening a workbook (SpreadsheetDocument.Open) with a missing calcChain part we should throw an exception.
    // Test for https://github.com/OfficeDev/Open-XML-SDK/issues/1281
    [Test]
    public void ThrowWithMissingCalcChainPart()
    {
        using var stmSpd = GetStream(TestFiles.MissingCalcChainPart, false);
        using var doc = SpreadsheetDocument.Open(stmSpd, false);

        Assert.ThrowsExactly<InvalidOperationException>(doc.LoadAllParts);
    }

    // When opening a workbook (SpreadsheetDocument.Open) with a missing calcChain part and OpenSettings
    // set to ignore, we should succeed the opening.
    // Test for https://github.com/OfficeDev/Open-XML-SDK/issues/1281
    [Test]
    public async Task SucceedWithMissingCalcChainPart()
    {
        var stmSpd = GetStream(TestFiles.MissingCalcChainPart, false);

        using var spd = SpreadsheetDocument.Open(stmSpd, false);

        spd.IgnoreCalculationChainPartRelationship();

        spd.LoadAllParts();

        await Assert.That(spd).IsNotNull();
    }

    // The relationships are only loaded once. So whoever goes on after the exception has to get all the others then,
    // because nothing tells them that some are missing.
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task MissingPartKeepsNoOthersFromLoading(bool isEditable)
    {
        using var stream = CreateWordDocumentWithoutImage(isInHeader: false);

        using (var document = WordprocessingDocument.Open(stream, isEditable))
        {
            var main = document.MainDocumentPart!;
            var exception = Assert.ThrowsExactly<InvalidOperationException>(() => _ = main.Document);
            await Assert.That(exception.Message).Contains("image");

            await Assert.That(main.Document!.Body).IsNotNull();
            await CheckParts(main);

            using var copy = new MemoryStream();
            using var clone = document.Clone(copy);
            await CheckParts(clone.MainDocumentPart!);
        }

        static async Task CheckParts(MainDocumentPart main)
        {
            await Assert.That(main.Parts.Select(_ => _.RelationshipId)).IsEquivalentTo(["first", "header", "last"]);
            await Assert.That(main.HyperlinkRelationships.Single().Id).IsEqualTo("link");
            await Assert.That(main.ExternalRelationships.Single().Id).IsEqualTo("external");
        }
    }

    // The second of the two parts that refer to it got a part for it, and everything that used that part threw
    [Test]
    public async Task MissingPartOfTwoPartsIsMissingInBoth()
    {
        using var stream = CreateWordDocumentWithoutImage(isInHeader: true);
        using var document = WordprocessingDocument.Open(stream, false);

        var main = document.MainDocumentPart!;
        Assert.ThrowsExactly<InvalidOperationException>(() => _ = main.Parts.Count());

        var header = main.HeaderParts.Single();
        Assert.ThrowsExactly<InvalidOperationException>(() => _ = header.Parts.Count());
        await Assert.That(header.Parts).IsEmpty();
        await Assert.That(document.GetAllParts().Select(_ => _.ContentType).Where(_ => _.StartsWith("image"))).IsEmpty();
    }

    // The main part, and maybe also the header, refers to an image that isn't in the package
    static MemoryStream CreateWordDocumentWithoutImage(bool isInHeader)
    {
        var stream = new MemoryStream();
        string image;
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new(new Body());
            main.AddNewPart<StyleDefinitionsPart>("first").Styles = new();
            var imagePart = main.AddImagePart(ImagePartType.Png, "image");
            imagePart.FeedData(new MemoryStream([1, 2, 3]));
            image = imagePart.Uri.OriginalString.TrimStart('/');
            var header = main.AddNewPart<HeaderPart>("header");
            header.Header = new();
            if (isInHeader)
            {
                header.AddPart(imagePart, "image");
            }

            main.AddNewPart<FooterPart>("last").Footer = new();
            main.AddHyperlinkRelationship(new("http://localhost/"), true, "link");
            main.AddExternalRelationship("urn:external", new("http://localhost/"), "external");
        }

        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            zip.GetEntry(image)!.Delete();
        }

        stream.Position = 0;
        return stream;
    }

    [Test]
    public async Task IsEncryptedOfficeFile_ReturnsTrue_ForEncryptedFile()
    {
        using var stream = GetStream(TestFiles.Encrypted_pptx, false);
        await Assert.That(OpenXmlPackage.IsEncryptedOfficeFile(stream)).IsTrue();
    }

    [Test]
    public async Task IsEncryptedOfficeFile_ReturnsFalse_ForUnencryptedFile()
    {
        using var stream = GetStream(TestFiles.Presentation, false);
        await Assert.That(OpenXmlPackage.IsEncryptedOfficeFile(stream)).IsFalse();
    }

    [Test]
    public void IsEncryptedOfficeFile_ThrowsArgumentException_ForUnseekableStream()
    {
        var unseekable = new UnseekableStream([]);
        Assert.ThrowsExactly<ArgumentException>(() => OpenXmlPackage.IsEncryptedOfficeFile(unseekable));
    }

    class UnseekableStream(byte[] bytes) : MemoryStream(bytes)
    {
        public override bool CanSeek => false;

        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override long Seek(long offset, SeekOrigin loc) => throw new NotSupportedException();
    }

    [Test]
    public async Task IsEncryptedOfficeFile_ReturnsTrue_ForEncryptedFilePath()
    {
        var filePath = GetTestFilePath(TestFiles.Encrypted_pptx);
        await Assert.That(OpenXmlPackage.IsEncryptedOfficeFile(filePath)).IsTrue();

        // Clean up the test file path
        File.Delete(filePath);
    }

    [Test]
    public async Task IsEncryptedOfficeFile_ReturnsFalse_ForUnencryptedFile_FromString()
    {
        var filePath = GetTestFilePath(TestFiles.Presentation);
        await Assert.That(OpenXmlPackage.IsEncryptedOfficeFile(filePath)).IsFalse();

        // Clean up the test file path
        File.Delete(filePath);
    }

    const string relationshipsContentType = "application/vnd.openxmlformats-package.relationships+xml";

    // Some programs leave the relationships out of [Content_Types].xml. System.IO.Packaging then ignores them,
    // so the document looked as if it had no parts.
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task OpenThrowsWhenRelationshipsHaveNoContentType(bool isEditable)
    {
        using var stream = CreateWordPackage(relationshipDeclarations: string.Empty);
        var before = stream.ToArray();

        var exception = Assert.ThrowsExactly<OpenXmlPackageException>(() => WordprocessingDocument.Open(stream, isEditable));

        await Assert.That(exception.Message).Contains(relationshipsContentType);
        await Assert.That(exception.Message).Contains("/_rels/.rels");

        // The stream is still open, and nothing was written to it
        await Assert.That(stream.CanRead).IsTrue();
        await Assert.That(stream.ToArray()).IsEquivalentTo(before, CollectionOrdering.Matching);
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task OpenThrowsForFileWhenRelationshipsHaveNoContentType(bool isEditable)
    {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".docx");

        try
        {
            using (var stream = CreateWordPackage(relationshipDeclarations: string.Empty))
            {
                File.WriteAllBytes(path, stream.ToArray());
            }

            var before = File.ReadAllBytes(path);

            Assert.ThrowsExactly<OpenXmlPackageException>(() => WordprocessingDocument.Open(path, isEditable));

            // The file is closed again, and nothing was written to it
            await Assert.That(File.ReadAllBytes(path)).IsEquivalentTo(before, CollectionOrdering.Matching);
        }
        finally
        {
            File.Delete(path);
        }
    }

    // The main part is found in these, but not the parts it refers to
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task OpenThrowsWhenRelationshipsOfAPartHaveNoContentType(bool isEditable)
    {
        using var stream = CreateWordPackage(
            $"""<Override PartName="/_rels/.rels" ContentType="{relationshipsContentType}"/>""",
            hasDocumentRelationships: true);

        var exception = Assert.ThrowsExactly<OpenXmlPackageException>(() => WordprocessingDocument.Open(stream, isEditable));

        await Assert.That(exception.Message).Contains("/word/_rels/document.xml.rels");
    }

    [Test]
    [Arguments($"""<Default Extension="rels" ContentType="{relationshipsContentType}"/>""")]
    [Arguments(
        $"""
         <Override PartName="/_rels/.rels" ContentType="{relationshipsContentType}"/>
         <Override PartName="/word/_rels/document.xml.rels" ContentType="{relationshipsContentType}"/>
         """)]
    public async Task OpenReadsRelationshipsOfAPartHoweverTheyAreDeclared(string relationshipDeclarations)
    {
        using var stream = CreateWordPackage(relationshipDeclarations, hasDocumentRelationships: true);
        using var word = WordprocessingDocument.Open(stream, false);

        await Assert.That(word.MainDocumentPart!.HyperlinkRelationships.Single().Id).IsEqualTo("link");
    }

    // System.IO.Packaging can only open such a stream on .NET, where it copies the stream
    [Test]
    public async Task OpenReadsStreamThatCannotSeek()
    {
        using var stream = CreateWordPackage($"""<Default Extension="rels" ContentType="{relationshipsContentType}"/>""");
        using var word = WordprocessingDocument.Open(new UnseekableStream(stream.ToArray()), false);

        await Assert.That(word.MainDocumentPart!.Document!.Body!.ChildElements.Count).IsEqualTo(1);
    }

    [Test]
    public async Task OpenThrowsForStreamThatCannotSeekWhenRelationshipsHaveNoContentType()
    {
        using var stream = CreateWordPackage(relationshipDeclarations: string.Empty);
        using var unseekable = new UnseekableStream(stream.ToArray());

        var exception = Assert.ThrowsExactly<OpenXmlPackageException>(() => WordprocessingDocument.Open(unseekable, false));

        await Assert.That(exception.Message).Contains("/_rels/.rels");
        await Assert.That(unseekable.CanRead).IsTrue();
    }

    // The content type decides what a relationship part is, not how it was declared
    [Test]
    [Arguments($"""<Default Extension="rels" ContentType="{relationshipsContentType}"/>""")]
    [Arguments($"""<Default Extension="RELS" ContentType="{relationshipsContentType}"/>""")]
    [Arguments($"""<Override PartName="/_rels/.rels" ContentType="{relationshipsContentType}"/>""")]
    public async Task OpenReadsRelationshipsHoweverTheyAreDeclared(string relationshipDeclarations)
    {
        using var stream = CreateWordPackage(relationshipDeclarations);
        using var word = WordprocessingDocument.Open(stream, false);

        await Assert.That(word.MainDocumentPart).IsNotNull();
        await Assert.That(word.MainDocumentPart!.Document!.Body!.ChildElements.Count).IsEqualTo(1);
    }

    [Test]
    [Arguments("", false)]
    [Arguments("", true)]
    [Arguments("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""", false)]
    [Arguments("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""", true)]
    [Arguments("<Types/>", false)]
    [Arguments("""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>""", false)]
    [Arguments("""<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">""", false)]
    [Arguments("""<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml"/></Types>""", false)]
    public async Task OpenThrowsWhenContentTypesAreNotValid(string contentTypes, bool isEditable)
    {
        using var stream = CreateWordPackage(relationshipDeclarations: string.Empty, contentTypes: contentTypes);
        var before = stream.ToArray();

        var exception = Assert.ThrowsExactly<OpenXmlPackageException>(() => WordprocessingDocument.Open(stream, isEditable));

        await Assert.That(exception.Message).Contains("[Content_Types].xml");
        await Assert.That(exception.InnerException).IsTypeOf<XmlException>();
        await Assert.That(stream.CanRead).IsTrue();
        await Assert.That(stream.ToArray()).IsEquivalentTo(before, CollectionOrdering.Matching);
    }

    // Nothing was ignored in these, so they open as before
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task OpenAllowsPackageWithoutRelationships(bool isEditable)
    {
        using var stream = CreateWordPackage(relationshipDeclarations: string.Empty, hasRelationships: false);
        using var word = WordprocessingDocument.Open(stream, isEditable);

        await Assert.That(word.MainDocumentPart).IsNull();
    }

    [Test]
    public async Task OpenAllowsEmptyPackage()
    {
        using var stream = new MemoryStream();

        using (new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
        }

        using var word = WordprocessingDocument.Open(stream, false);

        await Assert.That(word.MainDocumentPart).IsNull();
    }

    static MemoryStream CreateWordPackage(
        string relationshipDeclarations,
        bool hasRelationships = true,
        bool hasDocumentRelationships = false,
        string? contentTypes = null)
    {
        var stream = new MemoryStream();

        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            Write(
                zip,
                "[Content_Types].xml",
                contentTypes ??
                $"""
                 <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                 <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                   <Default Extension="xml" ContentType="application/xml"/>
                   {relationshipDeclarations}
                   <Override PartName="/word/document.xml" ContentType="{wordprocessingMlContentType}"/>
                 </Types>
                 """);

            if (hasRelationships)
            {
                Write(
                    zip,
                    "_rels/.rels",
                    """
                    <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                    </Relationships>
                    """);
            }

            if (hasDocumentRelationships)
            {
                Write(
                    zip,
                    "word/_rels/document.xml.rels",
                    """
                    <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="link" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="http://localhost/" TargetMode="External"/>
                    </Relationships>
                    """);
            }

            Write(
                zip,
                "word/document.xml",
                """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body><w:p/></w:body>
                </w:document>
                """);
        }

        stream.Position = 0;
        return stream;

        static void Write(ZipArchive zip, string name, string content)
        {
            using var writer = new StreamWriter(zip.CreateEntry(name).Open());
            writer.Write(content);
        }
    }
}
