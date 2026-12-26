// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Wordprocessing;
using static OfficeOpenXml.Tests.TestAssets;

namespace OfficeOpenXml.Tests;

public class MCSupport
{
    [Test]
    [Arguments(FileFormatVersions.Office2007, false)]
    [Arguments(FileFormatVersions.Office2010, true)]
    [Arguments(FileFormatVersions.Office2013, true)]
    [Arguments(FileFormatVersions.Microsoft365, true)]
    public async Task ProcessIgnorableLigatures(FileFormatVersions version, bool supported)
    {
        var ligatures = new Office2010.Word.Ligatures
        {
            Val = Office2010.Word.LigaturesValues.StandardContextual
        };
        var document = new Document(new Body(new Paragraph(new Run(new RunProperties(ligatures), new Text("office")))))
        {
            MCAttributes = new()
            {
                Ignorable = "w14"
            }
        };
        document.AddNamespaceDeclaration("w14", ligatures.NamespaceUri);

        using var stream = ProcessAndSave(document, version);
        using var saved = WordprocessingDocument.Open(stream, false);
        var values = saved.MainDocumentPart!.Document!
            .Descendants<Office2010.Word.Ligatures>()
            .Select(_ => _.Val!.InnerText!)
            .ToList();

        if (supported)
        {
            await Assert.That(values).IsEquivalentTo(["standardContextual"], CollectionOrdering.Matching);
        }
        else
        {
            await Assert.That(values).IsEmpty();
        }
    }

    [Test]
    [Arguments(FileFormatVersions.Office2007, "fallback")]
    [Arguments(FileFormatVersions.Office2010, "choice")]
    [Arguments(FileFormatVersions.Office2013, "choice")]
    [Arguments(FileFormatVersions.Microsoft365, "choice")]
    public async Task ProcessChoiceWithEarlierNamespace(FileFormatVersions version, string expected)
    {
        var choice = new AlternateContentChoice(new Run(new Text("choice")))
        {
            Requires = "w14"
        };
        var fallback = new AlternateContentFallback(new Run(new Text("fallback")));
        var document = new Document(new Body(new Paragraph(new AlternateContent(choice, fallback))));
        document.AddNamespaceDeclaration("w14", new Office2010.Word.Ligatures().NamespaceUri);

        using var stream = ProcessAndSave(document, version);
        using var saved = WordprocessingDocument.Open(stream, false);
        await Assert.That(saved.MainDocumentPart!.Document!.InnerText).IsEqualTo(expected);
    }

    static MemoryStream ProcessAndSave(Document document, FileFormatVersions version)
    {
        var stream = new MemoryStream();
        using (var created = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            created.AddMainDocumentPart().Document = document;
        }

        var settings = new OpenSettings
        {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessAllParts, version)
        };

        using (var processed = WordprocessingDocument.Open(stream, true, settings))
        {
            processed.Save();
        }

        return stream;
    }

    /// <summary>
    /// Load MC attribute
    /// set attributes
    /// </summary>
    [Test]
    public async Task LoadAttributeTest()
    {
        using (var stream = GetStream(TestFiles.Mcdoc, true))
        {
            using (var testDocument = WordprocessingDocument.Open(stream, true))
            {
                OpenXmlPart target = testDocument.MainDocumentPart!;
                OpenXmlPartRootElement? actual;
                actual = target!.RootElement;

                await Assert.That(actual!.MCAttributes!.Ignorable).IsNotNull();

                // get attribute, no exception thrown
                var attr = actual.GetAttribute("Ignorable", AlternateContent.MarkupCompatibilityNamespace);
                await Assert.That(attr.Value).IsEqualTo("w14 wp14");

                var list = actual.GetAttributes();
                await Assert.That(list.Contains(attr)).IsTrue();

                // set attribute
                actual.MCAttributes = null;

                actual.FirstChild!.MCAttributes = new();
                actual.FirstChild.MCAttributes.PreserveAttributes = "w14:editId";
                actual.FirstChild.SetAttribute(new("mc:PreserveElements", AlternateContent.MarkupCompatibilityNamespace, "w14:para"));

                actual.FirstChild.FirstChild!.MCAttributes = new();
                actual.FirstChild.FirstChild.MCAttributes.Ignorable = "w14";
                actual.FirstChild.FirstChild.RemoveAllChildren();

                actual.Save();
            }

            using (var testDocument = WordprocessingDocument.Open(stream, true))
            {
                OpenXmlPart target = testDocument.MainDocumentPart!;
                OpenXmlPartRootElement? actual;
                actual = target!.RootElement;

                await Assert.That(actual!.MCAttributes).IsNull();

                await Assert.That(actual.FirstChild!.MCAttributes!.PreserveAttributes).IsNotNull();

                await Assert.That(actual.FirstChild.HasChildren).IsTrue();

                // get attribute, no exception thrown
                var attr = actual.FirstChild.GetAttribute("PreserveAttributes", AlternateContent.MarkupCompatibilityNamespace);
                await Assert.That(attr.Value).IsEqualTo("w14:editId");

                var list = actual.FirstChild.GetAttributes();
                await Assert.That(list.Contains(attr)).IsTrue();
            }
        }
    }

    /// <summary>
    /// Load Ignorable attribute
    /// set attributes
    /// </summary>
    [Test]
    public void LoadIgnorable()
    {
        var settings = new OpenSettings
        {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, FileFormatVersions.Office2007),
        };

        using (var stream = GetStream(TestFiles.Mcdoc))
        using (var testDocument = WordprocessingDocument.Open(stream, false, settings))
        {
            var target = testDocument.MainDocumentPart;
            var root = target!.RootElement;
            var p1 = root!.FirstChild!.FirstChild;

            Assert.ThrowsExactly<KeyNotFoundException>(() =>
            {
                p1!.GetAttribute("editId", "http://schemas.microsoft.com/office/word/2008/9/12/wordml");
            });
        }
    }

    /// <summary>
    /// Load Preserve attribute
    /// set attributes
    /// </summary>
    [Test]
    public async Task LoadPreserveAttr()
    {
        var settings = new OpenSettings
        {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, FileFormatVersions.Office2007),
        };

        using (var stream = GetStream(TestFiles.Mcdoc))
        using (var testDocument = WordprocessingDocument.Open(stream, false, settings))
        {
            OpenXmlPart target = testDocument.MainDocumentPart!;
            var root = target!.RootElement;
            var ppr = root!.FirstChild!.FirstChild!.FirstChild;

            var attr = ppr!.GetAttribute("myattr", "http://schemas.microsoft.com/office/word/2008/9/12/wordml");
            await Assert.That(attr.Value).IsEqualTo("myattr");

            var space = ppr.FirstChild;
            attr = space!.GetAttribute("myattr", "http://schemas.microsoft.com/office/word/2008/9/12/wordml");
            await Assert.That(attr.Value).IsEqualTo("myattr");

            await Assert.That(space.ExtendedAttributes).HasSingleItem();

            var r = ppr.NextSibling();
            attr = r!.GetAttribute("myattr", "http://schemas.microsoft.com/office/word/2008/9/12/wordml");
            await Assert.That(attr.Value).IsEqualTo("myattr");
            await Assert.That(r.ExtendedAttributes).HasSingleItem();

            var rpr = r.FirstChild;
            attr = rpr!.GetAttribute("myanotherAttr", "http://schemas.microsoft.com/office/word/2008/9/12/wordml");
            await Assert.That(attr.Value).IsEqualTo("anotherattr");
            await Assert.That(r.ExtendedAttributes).HasSingleItem();
        }
    }

    /// <summary>
    /// Load ProcessContent
    /// </summary>
    [Test]
    public async Task LoadProcessContent()
    {
        var settings = new OpenSettings
        {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, FileFormatVersions.Office2007),
        };

        using (var stream = GetStream(TestFiles.MCExecl))
        using (var doc = SpreadsheetDocument.Open(stream, false, settings))
        {
            OpenXmlPart target = doc.WorkbookPart!.SharedStringTablePart!;
            var root = target!.RootElement;
            var si = root!.FirstChild;
            await Assert.That(si!.ExtendedAttributes).IsEmpty();

            await Assert.That(si.ChildElements.Count).IsEqualTo(3);

            var t = si.FirstChild;
            var attr = t!.GetAttribute("a", "http://schemas.microsoft.com/office/word/2008/9/16/wordprocessingDrawing");
            await Assert.That(attr.Value).IsEqualTo("a");
            attr = t.GetAttribute("b", "http://schemas.microsoft.com/office/word/2008/9/16/wordprocessingDrawing");
            await Assert.That(attr.Value).IsEqualTo("b");

            await Assert.That(t.ExtendedAttributes.Count()).IsEqualTo(2);
        }
    }

    /// <summary>
    /// Load ACB
    /// </summary>
    [Test]
    public async Task LoadACB()
    {
        var settings = new OpenSettings
        {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, FileFormatVersions.Office2007),
        };

        using (var stream = GetStream(TestFiles.Mcdoc, true))
        using (var testDocument = WordprocessingDocument.Open(stream, true, settings))
        {
            OpenXmlPart target = testDocument.MainDocumentPart!;
            var root = target!.RootElement;

            var run = root!.FirstChild!.FirstChild!.FirstChild!.NextSibling();
            var secondele = run!.FirstChild!.NextSibling();

            root.Save();

            await Assert.That(secondele).IsTypeOf<Picture>();
        }
    }

    /// <summary>
    /// Load ACB
    /// </summary>
    [Test]
    public async Task LoadACB2()
    {
        var settings = new OpenSettings
        {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, FileFormatVersions.Office2007),
        };

        using (var stream = GetStream(TestFiles.Mcppt))
        using (var doc = PresentationDocument.Open(stream, false, settings))
        {
            OpenXmlPart target = doc.PresentationPart!.TableStylesPart!;
            var root = target!.RootElement;

            var ele = root!.FirstChild;
            await Assert.That(ele).IsTypeOf<Drawing.TableStyleEntry>();
            var attr = ele!.GetAttribute("myattr", "http://schemas.microsoft.com/office/word/2008/9/16/wordprocessingDrawing");
            await Assert.That(attr.Value).IsEqualTo("1");
            await Assert.That(ele).IsTypeOf<Drawing.TableStyleEntry>();

            ele = ele.NextSibling();
            attr = ele!.GetAttribute("myattr", "http://schemas.microsoft.com/office/word/2008/9/16/wordprocessingDrawing");
            await Assert.That(attr.Value).IsEqualTo("2");
            await Assert.That(ele).IsTypeOf<Drawing.TableStyleEntry>();

            ele = ele.NextSibling();
            attr = ele!.GetAttribute("myattr", "http://schemas.microsoft.com/office/word/2008/9/16/wordprocessingDrawing");
            await Assert.That(attr.Value).IsEqualTo("3");
            await Assert.That(ele).IsTypeOf<Drawing.TableStyleEntry>();

            ele = ele.NextSibling();
            attr = ele!.GetAttribute("myattr", "http://schemas.microsoft.com/office/word/2008/9/16/wordprocessingDrawing");
            await Assert.That(attr.Value).IsEqualTo("4");
            await Assert.That(ele).IsTypeOf<Drawing.TableStyleEntry>();

            ele = ele.NextSibling();
            await Assert.That(ele).IsNull();
        }
    }

    /// <summary>
    /// Save other parts
    /// </summary>
    [Test]
    public async Task MCSave()
    {
        // Didn't process whole package, should not process style part
        var settings = new OpenSettings
        {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, FileFormatVersions.Office2007),
        };

        using (var stream = GetStream(TestFiles.Mcdoc, true))
        {
            using (var testDocument = WordprocessingDocument.Open(stream, true, settings))
            {
                OpenXmlPart target = testDocument.MainDocumentPart!;
                var root = target!.RootElement;
            }

            stream.Position = 0;

            // Open in full mode, style part still has MC
            using (var testDocument = WordprocessingDocument.Open(stream, true))
            {
                OpenXmlPart? target = testDocument.MainDocumentPart!;
                var root = target!.RootElement;
                OpenXmlElement? p1 = null;
                p1 = root!.FirstChild!.FirstChild;

                // should throw exception
                var attrs = p1!.GetAttributes();
                await Assert.That(attrs.Count).IsEqualTo(3);

                target = testDocument.MainDocumentPart!.StyleDefinitionsPart;
                root = target!.RootElement;
                var rprDefault = root!.FirstChild!.FirstChild;
                await Assert.That(rprDefault!.GetAttributes().Count).IsEqualTo(2);
            }

            stream.Position = 0;

            // Process whole package, should process style part
            settings.MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2007);
            using (var testDocument = WordprocessingDocument.Open(stream, true, settings))
            {
                OpenXmlPart target = testDocument.MainDocumentPart!;
                var root = target!.RootElement;
            }

            stream.Position = 0;

            // Open in full mode, style part has no MC
            using (var testDocument = WordprocessingDocument.Open(stream, true))
            {
                OpenXmlPart? target = testDocument.MainDocumentPart!;
                var root = target!.RootElement;

                OpenXmlElement? p1 = null;
                p1 = root!.FirstChild!.FirstChild;
                await Assert.That(p1!.GetAttributes().Count).IsEqualTo(3);

                target = testDocument.MainDocumentPart!.StyleDefinitionsPart;
                root = target!.RootElement;
                var rprDefault = root!.FirstChild!.FirstChild;
                await Assert.That(rprDefault!.GetAttributes()).HasSingleItem();
            }
        }
    }

    /// <summary>
    /// MCMustUnderstand.
    /// </summary>
    [Test]
    public async Task MCMustUnderstand()
    {
        var settings = new OpenSettings
        {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, FileFormatVersions.Office2007),
        };

        using (var stream = GetStream(TestFiles.Mcdoc, true))
        {
            using (var testDocument = WordprocessingDocument.Open(stream, true, settings))
            {
                var target = testDocument.MainDocumentPart;
                var root = target!.RootElement;
                root!.FirstChild!.MCAttributes = new()
                {
                    MustUnderstand = "w14",
                };

                var run = root.FirstChild.FirstChild!.FirstChild!.NextSibling();
                var secondele = run!.FirstChild!.NextSibling();

                await Assert.That(secondele is Picture).IsTrue();
            }

            stream.Position = 0;

            using (var testDocument = WordprocessingDocument.Open(stream, true, settings))
            {
                OpenXmlPart target = testDocument.MainDocumentPart!;

                // should throw exception here
                Assert.ThrowsExactly<NamespaceNotUnderstandException>(() =>
                {
                    var root = target!.RootElement;
                });
            }
        }
    }

    /// <summary>
    /// ParticalProperty.
    /// </summary>
    [Test]
    public async Task ParticalProperty()
    {
        var settings = new OpenSettings
        {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, FileFormatVersions.Office2007),
        };

        using (var stream = GetStream(TestFiles.SimpleSdt, true))
        {
            using (var testDocument = WordprocessingDocument.Open(stream, true, settings))
            {
                OpenXmlPart target = testDocument.MainDocumentPart!;
                var root = target!.RootElement;
                var sdt = root!.FirstChild!.FirstChild as SdtBlock;
                var sdtpr = sdt!.SdtProperties;

                var alias = sdt.SdtProperties!.FirstChild as SdtAlias;
                await Assert.That(alias!.Val!.Value).IsEqualTo("SDT1");
                alias.Val.Value = "newsdt";
            }

            settings.MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, FileFormatVersions.Office2007);
            stream.Position = 0;

            using (var testDocument = WordprocessingDocument.Open(stream, true, settings))
            {
                OpenXmlPart target = testDocument.MainDocumentPart!;
                var root = target!.RootElement;
                var sdt = root!.FirstChild!.FirstChild as SdtBlock;
                var sdtpr = sdt!.SdtProperties;

                var alias = sdt.SdtProperties!.FirstChild as SdtAlias;
                await Assert.That(alias!.Val!.Value).IsEqualTo("newsdt");
            }
        }
    }

    /// <summary>
    /// Write out extra xmlns attribute when the mc defined some prefix bug xmlwriter ignored its declaration
    /// </summary>
    [Test]
    public async Task WriteExtraAttr()
    {
        using (var testStream = GetStream(TestFiles.HelloO14, true))
        {
            using (var doc = WordprocessingDocument.Open(testStream, true))
            {
                // Touch the font table part.
                var fontTablePart = doc.MainDocumentPart!.GetPartsOfType<FontTablePart>().First();
                var root = fontTablePart.Fonts;

                var docNode = doc.MainDocumentPart.Document;
            }

            testStream.Position = 0;

            // Open it again, mark sure in font part, the "w14" prefix is still recognized
            using (var testDocument = WordprocessingDocument.Open(testStream, true))
            {
                OpenXmlPart target = testDocument.MainDocumentPart!.FontTablePart!;

                using (var stream = target!.GetStream())
                using (var reader = System.Xml.XmlReader.Create(stream))
                {
                    reader.Read();
                    reader.MoveToContent();

                    var ns = reader.LookupNamespace("w14");
                    await Assert.That(ns).IsNotNull();
                }
            }
        }
    }

    /// <summary>
    /// Bug718314.
    /// </summary>
    [Test]
    public async Task Bug718314()
    {
        using (var stream = new MemoryStream())
        {
            using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var mpart = doc.AddMainDocumentPart();
                mpart.Document = new();
                mpart.Document.Body = new();
                mpart.Document.Body.Append(new AlternateContent());
            }

            var s = new OpenSettings
            {
                MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2007),
            };

            using (var doc = WordprocessingDocument.Open(stream, true, s))
            {
                await Assert.That(doc.MainDocumentPart!.Document!.Body!.FirstChild).IsNull();
            }
        }
    }

    /// <summary>
    /// Bug718316.
    /// </summary>
    [Test]
    public async Task Bug718316()
    {
        using (var stream = new MemoryStream())
        {
            using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var mpart = doc.AddMainDocumentPart();
                mpart.Document = new();
                mpart.Document.Body = new();
                var ac = new AlternateContent();
                mpart.Document.Body.Append(ac);
                var c = new AlternateContentChoice();
                c.AddNamespaceDeclaration("w13", "http://w13");
                c.Requires = "w13";
                ac.Append(c);
            }

            var s = new OpenSettings
            {
                MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2007),
            };

            using (var doc = WordprocessingDocument.Open(stream, true, s))
            {
                await Assert.That(doc.MainDocumentPart!.Document!.Body!.FirstChild).IsNull();
            }
        }
    }
}
