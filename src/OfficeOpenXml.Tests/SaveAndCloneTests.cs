// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using NSubstitute;
using static DocumentFormat.OpenXml.Tests.TestAssets;
using Text = DocumentFormat.OpenXml.Wordprocessing.Text;

namespace DocumentFormat.OpenXml.Tests
{
    public class SaveAndCloneTests
    {
        [Test]
        public async Task CanCloneDocument()
        {
            using (var file = TemporaryFile.Create())
            {
                using (var stream = GetStream(TestFiles.Document))
                using (var source = WordprocessingDocument.Open(stream, false))
                using (var clone = source.Clone())
                {
                    var body = clone.MainDocumentPart.Document.Body;
                    body.InsertBefore(new Paragraph(new Run(new Text("Hello World"))), body.FirstChild);
                    using (var temp = clone.Clone(file.Path))
                    {
                        // clean up the temp package.
                    }

                    using (var dest = WordprocessingDocument.Open(file.Path, false))
                    {
                        await PackageAssert.NotEqual(source, dest);
                    }
                }
            }
        }

        [Test]
        public async Task CanDoFileBasedClone()
        {
            using (var tempFile = TemporaryFile.Create())
            using (var stream = GetStream(TestFiles.Document))
            using (var source = WordprocessingDocument.Open(stream, false))
            using (source.Clone(tempFile.Path, false))
            using (var dest = WordprocessingDocument.Open(tempFile.Path, false))
            {
                await PackageAssert.Equal(source, dest);
            }
        }

        [Test]
        public async Task CanDoFileBasedCloneSpreadsheet()
        {
            using (var tempFile = TemporaryFile.Create())
            using (var stream = GetStream(TestFiles.Spreadsheet))
            using (var source = SpreadsheetDocument.Open(stream, false))
            using (source.Clone(tempFile.Path, false))
            using (var dest = SpreadsheetDocument.Open(tempFile.Path, false))
            {
                await PackageAssert.Equal(source, dest);
            }
        }

        [Test]
        public async Task CanDoFileBasedClonePresentation()
        {
            using (var tempFile = TemporaryFile.Create())
            using (var stream = GetStream(TestFiles.Presentation))
            using (var source = PresentationDocument.Open(stream, false))
            using (source.Clone(tempFile.Path, false))
            using (var dest = PresentationDocument.Open(tempFile.Path, false))
            {
                await PackageAssert.Equal(source, dest);
            }
        }

        [Test]
        public void CanDoMultithreadedMultipleCloning()
        {
            using (var stream = GetStream(TestFiles.Document, true))
            using (var source = WordprocessingDocument.Open(stream, true))
            {
                Parallel.For(0, 10, index =>
                {
                    using (var clone1 = source.Clone())
                    {
                        var body1 = clone1.MainDocumentPart.Document.Body;
                        body1.GetFirstChild<Paragraph>()
                            .InsertBeforeSelf(new Paragraph(new Run(new Text("Clone 1"))));

                        using (var tempFile = TemporaryFile.Create())
                        using (var clone2 = clone1.Clone(tempFile.Path))
                        {
                            var body2 = clone2.MainDocumentPart.Document.Body;
                            body2.GetFirstChild<Paragraph>()
                                .InsertBeforeSelf(new Paragraph(new Run(new Text("Clone 2"))));
                        }

                        // Clone clone1 again.
                        using (var clone3 = clone1.Clone())
                        {
                            var body3 = clone3.MainDocumentPart.Document.Body;
                            body3.GetFirstChild<Paragraph>()
                                .InsertBeforeSelf(new Paragraph(new Run(new Text("Clone 3"))));
                        }

                        // Clone source again.
                        using (var clone4 = source.Clone())
                        {
                            var body4 = clone4.MainDocumentPart.Document.Body;
                            body4.GetFirstChild<Paragraph>()
                                .InsertBeforeSelf(new Paragraph(new Run(new Text("Clone 4"))));
                        }
                    }
                });
            }
        }

        [Test]
        public void CanDoMultithreadedSimpleCloning()
        {
            using (var stream = GetStream(TestFiles.Document, true))
            using (var source = WordprocessingDocument.Open(stream, true))
            {
                Parallel.For(0, 10, index =>
                {
                    using (var clone = source.Clone())
                    {
                        var body = clone.MainDocumentPart.Document.Body;
                        body.GetFirstChild<Paragraph>().InsertBeforeSelf(new Paragraph(new Run(new Text("Hello"))));
                    }
                });
            }
        }

        [Test]
        public void CanWildlyCloneAndFlush()
        {
            using (var input = GetStream(TestFiles.Document, true))
            using (var wordDoc = WordprocessingDocument.Open(input, true))
            {
                Parallel.For(0, 10, index =>
                {
                    using (var clone = wordDoc.Clone())
                    {
                        var secondClone = clone.Clone();
                        secondClone.MainDocumentPart.Document.Body
                            .GetFirstChild<Paragraph>()
                            .InsertBeforeSelf(new Paragraph(new Run(new Text("Changes."))));
                        secondClone.Package.Save();

                        // Change the main document part.
                        clone.MainDocumentPart.Document.Body
                                .GetFirstChild<Paragraph>()
                                .InsertBeforeSelf(new Paragraph(new Run(new Text("Changes."))));

                        // Create a new Custom XML part.
                        var part = clone.MainDocumentPart.AddCustomXmlPart(CustomXmlPartType.CustomXml);

                        using (var stream = part.GetStream())
                        using (var xw = XmlWriter.Create(stream))
                        using (var docProperties = GetStream(TestFiles.DocPropertiesPath))
                        {
                            XElement.Load(docProperties).WriteTo(xw);
                        }

                        // Flush the clone (the removal of which fixed the original error).
                        clone.Package.Save();

                        var thirdClone = clone.Clone();
                        thirdClone.MainDocumentPart.Document.Body
                            .GetFirstChild<Paragraph>()
                            .InsertBeforeSelf(new Paragraph(new Run(new Text("Changes."))));
                        thirdClone.Package.Save();

                        using (var tempFile = TemporaryFile.Create())
                        {
                            using (clone.Clone(tempFile.Path))
                            {
                            }
                        }
                    }
                });
            }
        }

        [Test]
        public async Task CanDoPackageBasedCloningWord()
        {
            using (var stream = GetStream(TestFiles.Document, true))
            using (var source = WordprocessingDocument.Open(stream, true))
            using (var ms = new MemoryStream())
            {
                using (var package = Package.Open(ms, FileMode.Create))
                {
                    _ = source.Clone(package);
                }

                ms.Position = 0;

                using (var destination = WordprocessingDocument.Open(ms, true))
                {
                    await PackageAssert.Equal(source, destination);
                }
            }
        }

        [Test]
        public async Task CanDoPackageBasedCloningSpreadsheet()
        {
            using (var stream = GetStream(TestFiles.Spreadsheet, true))
            using (var source = SpreadsheetDocument.Open(stream, true))
            using (var ms = new MemoryStream())
            {
                using (var package = Package.Open(ms, FileMode.Create))
                {
                    _ = source.Clone(package);
                }

                ms.Position = 0;

                using (var destination = SpreadsheetDocument.Open(ms, true))
                {
                    await PackageAssert.Equal(source, destination);
                }
            }
        }

        [Test]
        public async Task CanDoPackageBasedCloningPowerpoint()
        {
            using (var stream = GetStream(TestFiles.Presentation, true))
            using (var source = PresentationDocument.Open(stream, true))
            using (var ms = new MemoryStream())
            {
                using (var package = Package.Open(ms, FileMode.Create))
                {
                    _ = source.Clone(package);
                }

                ms.Position = 0;

                using (var destination = PresentationDocument.Open(ms, true))
                {
                    await PackageAssert.Equal(source, destination);
                }
            }
        }

        [Test]
        public async Task CanSaveAutosaveFalse()
        {
            using (var stream = new MemoryStream())
            {
                using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                {
                    package.AddMainDocumentPart();
                }

                using (var package = WordprocessingDocument.Open(stream, true, new OpenSettings { AutoSave = false }))
                {
                    await Assert.That(package.MainDocumentPart.Document).IsNull();
                    package.MainDocumentPart.Document = new Document();
                    await Assert.That(package.MainDocumentPart.Document).IsNotNull();

                    package.Save();
                }

                using (var package = WordprocessingDocument.Open(stream, false, new OpenSettings { AutoSave = false }))
                {
                    await Assert.That(package.MainDocumentPart).IsNotNull();
                    await Assert.That(package.MainDocumentPart.Document).IsNotNull();
                }
            }
        }

        [Test]
        public async Task CanSave()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var source = WordprocessingDocument.Open(stream, false))
            using (var memoryStream = new MemoryStream())
            using (var dest = source.Clone(memoryStream))
            {
                var document = dest.MainDocumentPart.Document;
                var body = document.Body;

                // Make whatever changes you want to make on any part of the document.
                body.GetFirstChild<Paragraph>().InsertBeforeSelf(new Paragraph(new Run(new Text("Hello World"))));

                // Get the document element's XML.
                var sb = new StringBuilder();
                using (var xw = XmlWriter.Create(sb))
                {
                    document.WriteTo(xw);
                }

                var sourceXml = sb.ToString();

                // Save the document.
                dest.Save();

                // Get the part's root element's XML.
                var partXml = dest.MainDocumentPart.GetXmlString();

                await Assert.That(partXml).IsEqualTo(sourceXml);
            }
        }

        [Test]
        public async Task CanSaveAsWord()
        {
            using (var tempFile = TemporaryFile.Create())
            using (var stream = GetStream(TestFiles.Document))
            using (var source = WordprocessingDocument.Open(stream, false))
            {
                using (source.Clone(tempFile.Path))
                {
                }

                using (var dest = WordprocessingDocument.Open(tempFile.Path, false))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Arguments(true)]
        [Arguments(false)]
        [Test]
        public async Task CanSaveProperty(bool canSave)
        {
            // Arrange
            var package = Substitute.ForPartsOf<OpenXmlPackage>();
            var feature = Substitute.For<IPackageFeature>();
            feature.Capabilities.Returns(canSave ? PackageCapabilities.Save : PackageCapabilities.None);
            package.Features.Set<IPackageFeature>(feature);

            // Act
            var result = package.CanSave;

            // Assert
            await Assert.That(result).IsEqualTo(canSave);
        }

        [Test]
        public async Task SaveWithoutClosing()
        {
            async Task<byte[]> GetNewSpreadsheet()
            {
                using (var stream = new MemoryStream())
                using (var source = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
                {
                    source.AddWorkbookPart();
                    source.WorkbookPart.Workbook = new Spreadsheet.Workbook();
                    source.WorkbookPart.Workbook.AppendChild(new Spreadsheet.Sheets());
                    source.Save();
                    source.WorkbookPart.Workbook.AppendChild(new Spreadsheet.Sheets());

                    await Assert.That(source.WorkbookPart.Workbook.ChildElements.Count).IsEqualTo(2);

                    return stream.ToArray();
                }
            }

            var bytes = await GetNewSpreadsheet();

            await Assert.That(bytes).IsNotEmpty();

            using (var stream = new MemoryStream(bytes))
            using (var source = SpreadsheetDocument.Open(stream, false))
            {
                await Assert.That(source.WorkbookPart.Workbook.ChildElements).HasSingleItem();
            }
        }

        [Test]
        public async Task CanSaveAsExcel()
        {
            using (var tempFile = TemporaryFile.Create())
            using (var stream = GetStream(TestFiles.Spreadsheet))
            using (var source = SpreadsheetDocument.Open(stream, false))
            {
                using (source.Clone(tempFile.Path))
                {
                }

                using (var dest = SpreadsheetDocument.Open(tempFile.Path, false))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Test]
        public async Task CanSaveAsPowerpoint()
        {
            using (var stream = GetStream(TestFiles.Presentation))
            using (var source = PresentationDocument.Open(stream, false))
            using (var tempFile = TemporaryFile.Create())
            {
                using (source.Clone(tempFile.Path))
                {
                }

                using (var dest = PresentationDocument.Open(tempFile.Path, false))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Test]
        public async Task CanDoStreamBasedCloningWord()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var source = WordprocessingDocument.Open(stream, false))
            using (var memoryStream = new MemoryStream())
            {
                using (source.Clone(memoryStream, true))
                {
                }

                memoryStream.Position = 0;

                using (var dest = WordprocessingDocument.Open(memoryStream, false))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Test]
        public async Task CanDoStreamBasedCloningExcel()
        {
            using (var stream = GetStream(TestFiles.Spreadsheet))
            using (var source = SpreadsheetDocument.Open(stream, false))
            using (var memoryStream = new MemoryStream())
            {
                using (source.Clone(memoryStream, true))
                {
                }

                memoryStream.Position = 0;

                using (var dest = SpreadsheetDocument.Open(memoryStream, false))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Test]
        public async Task CanDoStreamBasedCloningPowerpoint()
        {
            using (var stream = GetStream(TestFiles.Presentation))
            using (var source = PresentationDocument.Open(stream, false))
            using (var memoryStream = new MemoryStream())
            {
                using (source.Clone(memoryStream, false))
                {
                }

                memoryStream.Position = 0;

                using (var dest = PresentationDocument.Open(memoryStream, false))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Test]
        public async Task CloneRetainsPartNames()
        {
            // Arrange
            using var stream = new MemoryStream();
            using var presentation = PresentationDocument.Create(stream, PresentationDocumentType.Presentation);

            var presentationPart = presentation.AddPresentationPart();
            var slidePart = presentationPart.AddNewPart<SlidePart>();

            // Act
            using var duplicate = presentation.Clone();
            duplicate.PresentationPart.AddNewPart<SlidePart>();
            duplicate.Save();

            // Assert
            var items = duplicate.PresentationPart.SlideParts.ToList();
            await Assert.That(items).Count().IsEqualTo(2);
            await Assert.That(items[0].Uri.ToString()).IsEqualTo("/ppt/slides/slide1.xml");
            await Assert.That(items[1].Uri.ToString()).IsEqualTo("/ppt/slides/slide2.xml");
        }
    }
}
