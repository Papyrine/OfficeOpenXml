// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO.Packaging;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Validation;
using static OfficeOpenXml.Tests.TestAssets;
using A = OfficeOpenXml.Drawing;
using DW = OfficeOpenXml.Drawing.Wordprocessing;
using PIC = OfficeOpenXml.Drawing.Pictures;
using W = OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests
{
    public class DocxTests01
    {
        [Test]
        public async Task W055_Load_Save_Data_Bound_Content_Controls()
        {
            using (var stream = GetStream(TestFiles.DataBoundContentControls, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var body = doc.MainDocumentPart.Document.Body;
                var para = body.Elements<W.Paragraph>().First();
                var newPara = new W.Paragraph(
                    new W.Run(
                        new W.Text("Test")));
                para.InsertBeforeSelf(newPara);

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public async Task W054_Load_Save_Strict()
        {
            using var stream = GetStream(TestFiles.Strict01, true);
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                await Assert.That(doc.StrictRelationshipFound).IsTrue();

                var body = doc.MainDocumentPart.Document.Body;
                var para = body.Elements<W.Paragraph>().First();
                var newPara = new W.Paragraph(
                    new W.Run(
                        new W.Text("Test")));
                para.InsertBeforeSelf(newPara);
            }

            await ValidateRelationshipTypes(stream);
        }

        async Task ValidateRelationshipTypes(Stream stream)
        {
            using (var package = Package.Open(stream))
            {
                var part = package.GetPart(new Uri("/word/charts/chart1.xml", UriKind.Relative));

                var relationships = part.GetRelationships().ToList();
                await Assert.That(relationships).Count().IsEqualTo(1);
                await Assert.That(relationships[0].Id).IsEqualTo("rId1");
                await Assert.That(relationships[0].RelationshipType).IsEqualTo("http://schemas.openxmlformats.org/officeDocument/2006/relationships/package");

                var relationships2 = package.GetRelationships().OrderBy(r => r.Id).ToList();
                await Assert.That(relationships2).Count().IsEqualTo(3);
                await Assert.That(relationships2[0].Id).IsEqualTo("rId1");
                await Assert.That(relationships2[0].RelationshipType).IsEqualTo("http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument");
                await Assert.That(relationships2[1].Id).IsEqualTo("rId2");
                await Assert.That(relationships2[1].RelationshipType).IsEqualTo("http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties");
                await Assert.That(relationships2[2].Id).IsEqualTo("rId3");
                await Assert.That(relationships2[2].RelationshipType).IsEqualTo("http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties");
            }
        }

        [Test]
        public void W053_AddPart_ToOpenXmlPackage()
        {
            using (var stream1 = GetStream(TestFiles.Hyperlink, true))
            using (var stream2 = GetStream(TestFiles.Hyperlink, true))
            {
                using (var doc1 = WordprocessingDocument.Open(stream1, true))
                using (var doc2 = WordprocessingDocument.Open(stream2, true))
                {
                    var pkg1 = (OpenXmlPackage)doc1;
                    var pkg2 = (OpenXmlPackage)doc2;

                    var cp1 = pkg1.GetPartsOfType<CoreFilePropertiesPart>().First();
                    var cp2 = pkg2.GetPartsOfType<CoreFilePropertiesPart>().First();

                    pkg2.DeletePart(cp2);
                    pkg2.AddPart(cp1);
                }
            }
        }

        [Test]
        public async Task W052_CreateElementFromOuterXml()
        {
            using (var stream = GetStream(TestFiles.UnknownElement))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var cnt = mdp.Document.Descendants().Count();
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).HasSingleItem();
            }
        }

        [Test]
        public async Task W051_AddNewPart_ToOpenXmlPackage()
        {
            using (var stream = GetStream(TestFiles.Hyperlink, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var footer = doc.MainDocumentPart.AddNewPart<FooterPart>();
                footer.Footer = new W.Footer();
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public async Task W050_DeleteAdd_CoreExtendedProperties()
        {
            using (var stream = GetStream(TestFiles.Hyperlink, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var corePart = doc.CoreFilePropertiesPart;
                var appPart = doc.ExtendedFilePropertiesPart;

                doc.DeletePart(corePart);
                doc.DeletePart(appPart);
                var cfpp = doc.AddCoreFilePropertiesPart();

                var xml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><coreProperties><title>hello</title></coreProperties>";
                var corePropsByteArray = Encoding.UTF8.GetBytes(xml);
                using (var stream1 = new MemoryStream(corePropsByteArray))
                {
                    cfpp.FeedData(stream1);
                }

                var efpp = doc.AddExtendedFilePropertiesPart();
                efpp.Properties = new ExtendedProperties.Properties();

                var cusfpp = doc.AddCustomFilePropertiesPart();
                cusfpp.Properties = new CustomProperties.Properties();

                doc.AddDigitalSignatureOriginPart();

                doc.AddExtendedPart("relType", "contentType/xml", ".xml");
                var tnPart = doc.AddThumbnailPart(ThumbnailPartType.Jpeg);
                doc.DeletePart(tnPart);
                tnPart = doc.AddThumbnailPart("image/jpg");

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public async Task W049_AddNewPart_ToPackage()
        {
            using (var stream = GetStream(TestFiles.Hyperlink, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var wpcp = doc.AddNewPart<RibbonExtensibilityPart>("application/xml", "rid1232131");
                wpcp.CustomUI = new Office.CustomUI.CustomUI();
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public void W048_AddNewPart_ToPackage()
        {
            using (var stream = GetStream(TestFiles.Hyperlink, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                Assert.ThrowsExactly<ArgumentOutOfRangeException>(() =>
                {
                    doc.AddNewPart<RibbonExtensibilityPart>("myfunnycontenttype", "rid1232131");
                });
            }
        }

        [Test]
        public async Task W047_AddNewPart_ToPackage()
        {
            using (var stream = GetStream(TestFiles.Hyperlink, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var wpcp = doc.AddNewPart<RibbonExtensibilityPart>("rid123123");
                wpcp.CustomUI = new Office.CustomUI.CustomUI();
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public async Task W046_AddNewPart_ToPackage()
        {
            using (var stream = GetStream(TestFiles.Hyperlink, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var mdp = doc.MainDocumentPart;

                doc.DeletePart(mdp);

                var wpcp = doc.AddNewPart<RibbonExtensibilityPart>();
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).HasSingleItem();
            }
        }

        [Test]
        public async Task W045_AddNewPart_ToPart()
        {
            using (var stream = GetStream(TestFiles.Hyperlink, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var wpcp = doc.MainDocumentPart.AddNewPart<WordprocessingCommentsPart>("application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml", "rid1232131");
                wpcp.Comments = new W.Comments();
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public void W044_AddNewPart_ToPart()
        {
            using (var stream = GetStream(TestFiles.Hyperlink, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                Assert.ThrowsExactly<ArgumentOutOfRangeException>(() =>
                {
                    doc.MainDocumentPart.AddNewPart<WordprocessingCommentsPart>("myfunnycontenttype", "rid1232131");
                });
            }
        }

        [Test]
        public async Task W043_AddNewPart()
        {
            using (var stream = GetStream(TestFiles.Hyperlink, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var wpcp = doc.MainDocumentPart.AddNewPart<WordprocessingCommentsPart>("rid123123");
                wpcp.Comments = new W.Comments();
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public async Task W042_AddNewPart()
        {
            using (var stream = GetStream(TestFiles.Hyperlink, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var wpcp = doc.MainDocumentPart.AddNewPart<WordprocessingCommentsPart>();
                wpcp.Comments = new W.Comments();
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public async Task W041_AddAlternativeFormatImportPart()
        {
            using (var stream = GetStream(TestFiles.Hyperlink, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                doc.MainDocumentPart.AddAlternativeFormatImportPart(AlternativeFormatImportPartType.Html);

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public async Task W040_AddExternalRelationship()
        {
            const string ResourceRelationshipType = "http://resourceRelType";

            using (var stream = GetStream(TestFiles.Hyperlink, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var mdp = doc.MainDocumentPart;
                var hl = mdp.HyperlinkRelationships;

                mdp.AddExternalRelationship(
                    ResourceRelationshipType,
                    new Uri(@"c:/resources/image1.jpg", UriKind.Absolute),
                    "rId12345");
                mdp.AddExternalRelationship(
                    ResourceRelationshipType,
                    new Uri(@"c:/resources/image1.jpg", UriKind.Absolute));

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public async Task W039_ChangeDocumentType()
        {
            using (var stream = GetStream(TestFiles.Document, true))
            using (var package = Package.Open(stream, FileMode.Open, FileAccess.ReadWrite))
            using (var doc = WordprocessingDocument.Open(package))
            {
                doc.ChangeDocumentType(WordprocessingDocumentType.Template);

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W038_DocxCreation_Package()
        {
            using (var stream = GetStream(TestFiles.Document, true))
            using (var package = Package.Open(stream, FileMode.Open, FileAccess.ReadWrite))
            using (var doc = WordprocessingDocument.Open(package))
            {
                var cnt = doc.MainDocumentPart.Document.Descendants().Count();
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W037_DocxCreation_Package_Settings()
        {
            using (var stream = GetStream(TestFiles.Document, true))
            using (var package = Package.Open(stream, FileMode.Open, FileAccess.ReadWrite))
            {
                var openSettings = new OpenSettings
                {
                    MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013),
                };

                using (var doc = WordprocessingDocument.Open(package, openSettings))
                {
                    var cnt = doc.MainDocumentPart.Document.Descendants().Count();
                    var s = doc.MarkupCompatibilityProcessSettings;

                    var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                    await Assert.That(v.Validate(doc).Count()).IsEqualTo(35);
                }
            }
        }

        [Test]
        public void W036_DocxCreation_File()
        {
            using (var stream = GetStream(TestFiles.Document, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                Assert.ThrowsExactly<OpenXmlPackageException>(() =>
                    {
                        doc.AddMainDocumentPart();
                        doc.MainDocumentPart.Document =
                            new W.Document(
                            new W.Body(
                                new W.Paragraph(
                                new W.Run(
                                    new W.Text("Hello World!")))));
                        doc.MainDocumentPart.Document.Save();
                    });
            }
        }

        [Test]
        public async Task W035_DocxCreation_Package()
        {
            using (var ms = new MemoryStream())
            using (var package = Package.Open(ms, FileMode.Create, FileAccess.ReadWrite))
            using (var doc = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document))
            {
                doc.AddMainDocumentPart();
                doc.MainDocumentPart.Document =
                    new W.Document(
                    new W.Body(
                        new W.Paragraph(
                        new W.Run(
                            new W.Text("Hello World!")))));
                doc.MainDocumentPart.Document.Save();

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public async Task W034_DocxCreation()
        {
            using (var ms = new MemoryStream())
            using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
            {
                doc.AddMainDocumentPart();
                doc.MainDocumentPart.Document =
                    new W.Document(
                    new W.Body(
                        new W.Paragraph(
                        new W.Run(
                            new W.Text("Hello World!")))));
                doc.MainDocumentPart.Document.Save();

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public async Task W033_DocxCreation()
        {
            using (var ms = new MemoryStream())
            using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
            {
                doc.AddMainDocumentPart();
                doc.MainDocumentPart.Document =
                    new W.Document(
                    new W.Body(
                        new W.Paragraph(
                        new W.Run(
                            new W.Text("Hello World!")))));
                doc.MainDocumentPart.Document.Save();

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public async Task W032_AnnotationsOnElements()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var fp = mdp.Document.Body.ElementAtOrDefault(0);

                fp.AddAnnotation("Test");

                await Assert.That(fp.Annotation(typeof(string))).IsNotNull();
                await Assert.That(fp.Annotation<string>()).IsNotNull();
                await Assert.That(fp.Annotations(typeof(string))).IsNotNull();
                await Assert.That(fp.Annotations<string>()).IsNotNull();

                fp.RemoveAnnotations<string>();
                fp.RemoveAnnotations(typeof(string));

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W031_AnnotationsOnParts()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                mdp.AddAnnotation("Test");

                var firstAnno = mdp.Annotation(typeof(string));
                var f = mdp.Annotation<string>();
                var a1 = mdp.Annotations(typeof(string));
                var a2 = mdp.Annotations<string>();

                mdp.RemoveAnnotations<string>();
                mdp.RemoveAnnotations(typeof(string));

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W030_DeleteReferenceRelationship2()
        {
            using (var stream = GetStream(TestFiles.Document, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var mdp = doc.MainDocumentPart;
                var r = mdp.GetReferenceRelationship("rId26");

                mdp.DeleteReferenceRelationship("rId26");

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc).Count()).IsEqualTo(2);
            }
        }

        [Test]
        public void W029_NonExistant_ReferenceRelationship()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;

                Assert.ThrowsExactly<KeyNotFoundException>(() => mdp.GetReferenceRelationship("rId1"));
            }
        }

        [Test]
        public async Task W028_Ancestors()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var f = mdp.Document.Body.GetFirstChild<W.Paragraph>();

                await Assert.That(f.Ancestors()).IsNotNull();
                await Assert.That(f.Ancestors<W.Paragraph>()).IsNotNull();
            }
        }

        [Test]
        public void W027_PreviousSibling_NextSibling()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var l = mdp.Document.Body.LastChild;
                var p = l.PreviousSibling();

                p = l.PreviousSibling<W.Paragraph>();

                var f = mdp.Document.Body.GetFirstChild<W.Paragraph>();
                var n = f.NextSibling();

                n = f.NextSibling<W.Paragraph>();
            }
        }

        [Test]
        public async Task W026_AddRemoveNamespaceDeclaration()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var firstPara = mdp.Document.Body.LastChild;

                firstPara.AddNamespaceDeclaration("f", "http://ericwhite.com");
                firstPara.RemoveNamespaceDeclaration("f");

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W025_ClearAllAttributes()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var firstPara = mdp.Document.Body.LastChild;

                firstPara.ClearAllAttributes();

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W024_LastChild_LookupPrefix()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var firstPara = mdp.Document.Body.LastChild;
                var p = firstPara.LookupPrefix("http://schemas.openxmlformats.org/wordprocessingml/2006/main");
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W023_NamespaceDeclarations()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var firstPara = mdp.Document.Body.FirstChild;
                var ns = firstPara.NamespaceDeclarations;
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W022_InnerXml_InnerText()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var firstPara = mdp.Document.Body.FirstChild;
                var s = firstPara.InnerXml;
                var s2 = firstPara.InnerText;
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W021_OuterXml()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var firstPara = mdp.Document.Body.FirstChild;
                var s = firstPara.OuterXml;
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W020_GetAttribute()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var firstPara = mdp.Document.Body.FirstChild;
                var atts = firstPara.GetAttributes();
                var att = atts.First();

                firstPara.GetAttribute(att.LocalName, att.NamespaceUri);

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W019_SetAttributes()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var firstPara = mdp.Document.Body.FirstChild;
                var atts = firstPara.GetAttributes();

                foreach (var att in atts)
                {
                    firstPara.RemoveAttribute(att.LocalName, att.NamespaceUri);
                }

                firstPara.SetAttributes(atts);

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W018_RemoveAttributes()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var firstPara = mdp.Document.Body.FirstChild;
                firstPara.RemoveAttribute("displacedByCustomXml", "http://schemas.openxmlformats.org/wordprocessingml/2006/main");

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W017_InsertBefore_InsertAfter()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var newPara = new W.Paragraph(
                    new W.Run(
                        new W.Text("Hello")));
                var firstPara = mdp.Document.Body.Elements<W.Paragraph>().FirstOrDefault();
                mdp.Document.Body.InsertBefore(newPara, firstPara);

                var newPara2 = (OpenXmlElement)newPara.Clone();
                mdp.Document.Body.InsertAfter(newPara2, firstPara);

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W016_InsertAfterSelf()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var newPara = new W.Paragraph(
                    new W.Run(
                        new W.Text("Hello")));
                var firstPara = mdp.Document.Body.Elements<W.Paragraph>().FirstOrDefault();

                firstPara.InsertAfterSelf(newPara);

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                await Assert.That(v.Validate(doc)).HasSingleItem();
            }
        }

        [Test]
        public async Task W015_InsertBeforeSelf()
        {
            using (var stream = GetStream(TestFiles.Document))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var newPara = new W.Paragraph(
                    new W.Run(
                        new W.Text("Hello")));
                var firstPara = mdp.Document.Body.Elements<W.Paragraph>().FirstOrDefault();

                firstPara.InsertBeforeSelf(newPara);

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);

                var errors = v.Validate(doc).ToList();
                await Assert.That(errors).Count().IsEqualTo(1);
                await Assert.That(errors[0].Id).IsEqualTo("Sem_UniqueAttributeValue");
            }
        }

        [Test]
        public async Task W014_MaxCharactersInPart()
        {
            using (var stream = GetStream(TestFiles.Hyperlink))
            {
                var openSettings = new OpenSettings
                {
                    MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, FileFormatVersions.Office2013),
                    MaxCharactersInPart = 1000,
                };

                using (var doc = WordprocessingDocument.Open(stream, false, openSettings))
                {
                    var validator = new OpenXmlValidator(FileFormatVersions.Office2013);
                    var cnt = validator.Validate(doc).Count();

                    await Assert.That(cnt).IsEqualTo(5);
                }
            }
        }

        [Test]
        public async Task W013_MarkupCompat_ProcessLoadedPartsOnly()
        {
            using (var stream = GetStream(TestFiles.Hyperlink))
            {
                var openSettings = new OpenSettings
                {
                    MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, FileFormatVersions.Office2013),
                };

                using (var doc = WordprocessingDocument.Open(stream, false, openSettings))
                {
                    var validator = new OpenXmlValidator(FileFormatVersions.Office2013);
                    var results = validator.Validate(doc);

                    await Assert.That(results).IsEmpty();
                }
            }
        }

        [Test]
        public async Task W012_MarkupCompat_ProcessAllParts()
        {
            var openSettings = new OpenSettings
            {
                MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013),
            };

            using (var stream = GetStream(TestFiles.Hyperlink))
            using (var doc = WordprocessingDocument.Open(stream, false, openSettings))
            {
                var validator = new OpenXmlValidator(FileFormatVersions.Office2013);
                var cnt = validator.Validate(doc).Count();

                await Assert.That(cnt).IsEqualTo(0);
            }
        }

        [Test]
        public void W011_MarkupCompat_InvalidValidation()
        {
            var openSettings = new OpenSettings
            {
                MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2013),
            };

            using (var stream = GetStream(TestFiles.Hyperlink))
            using (var doc = WordprocessingDocument.Open(stream, false, openSettings))
            {
                Assert.ThrowsExactly<InvalidOperationException>(() =>
                {
                    var validator = new OpenXmlValidator(FileFormatVersions.Office2007);
                    var cnt = validator.Validate(doc).Count();

                    validator = new OpenXmlValidator(FileFormatVersions.Office2010);
                    cnt += validator.Validate(doc).Count();

                    validator = new OpenXmlValidator(FileFormatVersions.Office2013);
                    cnt += validator.Validate(doc).Count();

                    SyncAssert.True(cnt == 0, "Expected no validation errors");
                });
            }
        }

        [Test]
        public async Task W010_HyperlinkRelationships()
        {
            using (var stream = GetStream(TestFiles.Hyperlink))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var mdp = doc.MainDocumentPart;
                var extRels = mdp.HyperlinkRelationships;
                var hyperlinkRel = extRels.First();
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public void W009_DeleteAllParts()
        {
            using (var stream = GetStream(TestFiles.CommentsDocx, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var allParts = doc.GetAllParts();

                Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => doc.DeleteParts(allParts));
            }
        }

        [Test]
        public async Task W008_AddImageToDocx()
        {
            using (var stream = GetStream(TestFiles.CommentsDocx, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var mainPart = doc.MainDocumentPart;
                var imagePart = mainPart.AddImagePart(ImagePartType.Jpeg);

                using (var image = GetStream(TestFiles.Image))
                {
                    imagePart.FeedData(image);
                }

                AddImageToBody(doc, mainPart.GetIdOfPart(imagePart));

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).HasSingleItem();
            }
        }

        [Test]
        public async Task W0056_AddImageToDocxWithMimeType()
        {
            using (var stream = GetStream(TestFiles.CommentsDocx, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var mainPart = doc.MainDocumentPart;
                var imagePart = mainPart.AddImagePart("image/jpeg", null);

                using (var image = GetStream(TestFiles.Image))
                {
                    imagePart.FeedData(image);
                }

                AddImageToBody(doc, mainPart.GetIdOfPart(imagePart));

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).HasSingleItem();
            }
        }

        [Test]
        public async Task W0057_AddImageToDocxWithMimeType()
        {
            using (var stream = GetStream(TestFiles.CommentsDocx, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var mainPart = doc.MainDocumentPart;
                var imagePart = mainPart.AddNewPart<ImagePart>("image/jpeg", null);

                using (var image = GetStream(TestFiles.Image))
                {
                    imagePart.FeedData(image);
                }

                AddImageToBody(doc, mainPart.GetIdOfPart(imagePart));

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).HasSingleItem();
            }
        }

        [Test]
        public async Task W0058_AddImageToDocxWithMimeType()
        {
            using (var stream = GetStream(TestFiles.CommentsDocx, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var mainPart = doc.MainDocumentPart;
                var imagePart = mainPart.AddNewPart<ImagePart>("image/jpeg");

                using (var image = GetStream(TestFiles.Image))
                {
                    imagePart.FeedData(image);
                }

                AddImageToBody(doc, mainPart.GetIdOfPart(imagePart));

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).HasSingleItem();
            }
        }

        [Test]
        public async Task W0059_AddImageToDocxWithMimeType()
        {
            using (var stream = GetStream(TestFiles.CommentsDocx, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var mainPart = doc.MainDocumentPart;
                var imagePart = mainPart.AddImagePart("image/jpeg");

                using (var image = GetStream(TestFiles.Image))
                {
                    imagePart.FeedData(image);
                }

                AddImageToBody(doc, mainPart.GetIdOfPart(imagePart));

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).HasSingleItem();
            }
        }

        void AddImageToBody(WordprocessingDocument wordDoc, string relationshipId)
        {
            // Define the reference of the image.
            var element =
                 new W.Drawing(
                     new DW.Inline(
                         new DW.Extent
                         {
                             Cx = 990000L,
                             Cy = 792000L
                         },
                         new DW.EffectExtent
                         {
                             LeftEdge = 0L,
                             TopEdge = 0L,
                             RightEdge = 0L,
                             BottomEdge = 0L,
                         },
                         new DW.DocProperties
                         {
                             Id = 1U,
                             Name = "Picture 1",
                         },
                         new DW.NonVisualGraphicFrameDrawingProperties(
                             new A.GraphicFrameLocks
                             {
                                 NoChangeAspect = true
                             }),
                         new A.Graphic(
                             new A.GraphicData(
                                 new PIC.Picture(
                                     new PIC.NonVisualPictureProperties(
                                         new PIC.NonVisualDrawingProperties
                                         {
                                             Id = 0U,
                                             Name = "New Bitmap Image.jpg",
                                         },
                                         new PIC.NonVisualPictureDrawingProperties()),
                                     new PIC.BlipFill(
                                         new A.Blip(
                                             new A.BlipExtensionList(
                                                 new A.BlipExtension
                                                 {
                                                     Uri =
                                                       "{28A0092B-C50C-407E-A947-70E740481C1C}",
                                                 }))
                                         {
                                             Embed = relationshipId,
                                             CompressionState =
                                             A.BlipCompressionValues.Print,
                                         },
                                         new A.Stretch(
                                             new A.FillRectangle())),
                                     new PIC.ShapeProperties(
                                         new A.Transform2D(
                                             new A.Offset
                                             {
                                                 X = 0L,
                                                 Y = 0L
                                             },
                                             new A.Extents
                                             {
                                                 Cx = 990000L,
                                                 Cy = 792000L
                                             }),
                                         new A.PresetGeometry(
                                             new A.AdjustValueList())
                                         {
                                             Preset = A.ShapeTypeValues.Rectangle
                                         })))
                             {
                                 Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture"
                             }))
                     {
                         DistanceFromTop = 0U,
                         DistanceFromBottom = 0U,
                         DistanceFromLeft = 0U,
                         DistanceFromRight = 0U,
                         EditId = "50D07946",
                     });
            wordDoc.MainDocumentPart.Document.Body.AppendChild(new W.Paragraph(new W.Run(element)));
        }

        [Test]
        public async Task W007_GetPartById_DeleteParts()
        {
            using (var stream = GetStream(TestFiles.CommentsDocx, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var partList = new[] { doc.MainDocumentPart.GetPartById("rId1") };
                doc.MainDocumentPart.DeleteParts(partList);

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public async Task W006_RemoveCommentsPart()
        {
            using (var stream = GetStream(TestFiles.CommentsDocx, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var commentsPart = doc.MainDocumentPart.WordprocessingCommentsPart;
                doc.MainDocumentPart.DeletePart(commentsPart);

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs.Count()).IsEqualTo(3);
            }
        }

        [Test]
        public async Task W005_AddCommentsPart()
        {
            const string author = "Some Name";
            const string comment = "A comment.";
            const string initials = "ABC";
            const string id = "0";

            using (var stream = GetStream(TestFiles.Plain, true))
            using (var doc = WordprocessingDocument.Open(stream, true))
            {
                var firstParagraph =
                    doc.MainDocumentPart.Document.Descendants<W.Paragraph>().First();
                W.Comments comments = null;

                var commentPart =
                    doc.MainDocumentPart.AddNewPart<WordprocessingCommentsPart>();
                commentPart.Comments = new W.Comments();
                comments = commentPart.Comments;

                var p = new W.Paragraph(new W.Run(new W.Text(comment)));
                var cmt =
                    new W.Comment
                    {
                        Id = id,
                        Author = author,
                        Initials = initials,
                        Date = DateTime.Now,
                    };
                cmt.AppendChild(p);
                comments.AppendChild(cmt);
                comments.Save();

                firstParagraph.InsertBefore(
                    new W.CommentRangeStart
                    {
                        Id = id
                    },
                    firstParagraph.GetFirstChild<W.Run>());

                var cmtEnd = firstParagraph.InsertAfter(
                    new W.CommentRangeEnd
                    {
                        Id = id
                    },
                    firstParagraph.Elements<W.Run>().Last());

                firstParagraph.InsertAfter(new W.Run(
                    new W.CommentReference
                    {
                        Id = id
                    }), cmtEnd);
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        public async Task W004_DocxCreation()
        {
            using (var ms = new MemoryStream())
            using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
            {
                // Add a new main document part.
                doc.AddMainDocumentPart();

                // Create the Document DOM.
                doc.MainDocumentPart.Document =
                    new W.Document(
                    new W.Body(
                        new W.Paragraph(
                        new W.Run(
                            new W.Text("Hello World!")))));

                // Save changes to the main document part.
                doc.MainDocumentPart.Document.Save();

                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errs = v.Validate(doc);

                await Assert.That(errs).IsEmpty();
            }
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007, 415)]
        [Arguments(FileFormatVersions.Office2010, 0)]
        [Arguments(FileFormatVersions.Office2013, 1)]
        public async Task W003_DocxValidation(FileFormatVersions version, int count)
        {
            using (var stream = GetStream(TestFiles.Document, false))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var validator = new OpenXmlValidator(version);

                await Assert.That(validator.Validate(doc).Count()).IsEqualTo(count);
            }
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007)]
        [Arguments(FileFormatVersions.Office2010)]
        [Arguments(FileFormatVersions.Office2013)]
        public async Task W002_PlainDocxValidation(FileFormatVersions version)
        {
            using (var stream = GetStream(TestFiles.Plain, false))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var validator = new OpenXmlValidator(version);

                await Assert.That(validator.Validate(doc)).IsEmpty();
            }
        }

        [Test]
        public async Task W001_OpenMemoryStream()
        {
            using (var stream = GetStream(TestFiles.Plain, true))
            using (var wDoc = WordprocessingDocument.Open(stream, true))
            {
                await Assert.That(wDoc.MainDocumentPart.Document.Descendants().Count()).IsEqualTo(11);
            }
        }
    }
}
