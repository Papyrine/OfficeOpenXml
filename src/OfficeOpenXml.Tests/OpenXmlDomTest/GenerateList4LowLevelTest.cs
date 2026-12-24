// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using static DocumentFormat.OpenXml.Tests.TestAssets;

namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// Generate list of type and associating (attribute/child element) properties for low-level testing.
    /// </summary>
    public class GenerateList4LowLevelTest : OpenXmlDomTestBase
    {
        [Test]
        public async Task TestAutosaveAfterSettingNullRootElement()
        {
            using (var stream = GetStream(TestDataStorage.V2FxTestFiles.Bvt.Complex2005_12rtm, true))
            {
                using (var doc = WordprocessingDocument.Open(stream, true))
                {
                    await Assert.That(doc.MainDocumentPart).IsNotNull();
                    await Assert.That(doc.MainDocumentPart.Document).IsNotNull();
                    Assert.ThrowsExactly<ArgumentNullException>(() => doc.MainDocumentPart.Document = null);
                }

                using (var doc = WordprocessingDocument.Open(stream, true))
                {
                    await Assert.That(doc.MainDocumentPart.Document).IsNotNull();
                }
            }
        }

        [Test]

        // [Description("O14:537826")]
        public async Task TestRootElementOfVmlDrawingPartIsLoadedAsUnknown()
        {
            using (var stream = GetStream(TestDataStorage.V2FxTestFiles.BugRegression._537826vmlpart))
            using (var vmldoc = SpreadsheetDocument.Open(stream, false))
            {
                var vmlDrawingPart = vmldoc.WorkbookPart.GetPartById("rId1").GetPartById("rId1");
                var vmlPart = await Assert.That(vmlDrawingPart).IsTypeOf<VmlDrawingPart>();

                await Assert.That(vmlPart.RootElement).IsNull();

                using (var reader = OpenXmlReader.Create(vmlDrawingPart))
                {
                    await Assert.That(reader.Read()).IsTrue();
                    await Assert.That(reader.LoadCurrentElement()).IsTypeOf<OpenXmlUnknownElement>();
                }
            }
        }

        [Test]
        public async Task TestAssertInInnerTextForPlusSymbol()
        {
            // same issue for SByteValue, Int16Value, IntegerValue, DecimalValue, SingleValue, DoubleValue
            {
                var v = new SByteValue();
                v.InnerText = "+100";
                var v2 = v.Value;
                var t = v.InnerText;

                // Verify value and text
                await Assert.That(v2).IsEqualTo((sbyte)100);
                await Assert.That(t).IsEqualTo("+100");
            }

            {
                var v = new Int16Value();
                v.InnerText = "+100";
                var v2 = v.Value;
                var t = v.InnerText;

                // Verify value and text
                await Assert.That(v2).IsEqualTo((short)100);
                await Assert.That(t).IsEqualTo("+100");
            }

            {
                var v = new Int32Value();
                v.InnerText = "+100";
                var v2 = v.Value;
                var t = v.InnerText;

                // Verify value and text
                await Assert.That(v2).IsEqualTo(100);
                await Assert.That(t).IsEqualTo("+100");
            }

            {
                var v = new IntegerValue();
                v.InnerText = "+100";
                var v2 = v.Value;
                var t = v.InnerText;

                // Verify value and text
                await Assert.That(v2).IsEqualTo(100L);
                await Assert.That(t).IsEqualTo("+100");
            }

            {
                var v = new DecimalValue();
                v.InnerText = "+100";
                var v2 = v.Value;
                var t = v.InnerText;

                // Verify value and text
                await Assert.That(v2).IsEqualTo(100M);
                await Assert.That(t).IsEqualTo("+100");
            }

            {
                var v = new SingleValue();
                v.InnerText = "+100";
                var v2 = v.Value;
                var t = v.InnerText;

                // Verify value and text
                await Assert.That(v2).IsEqualTo(100F);
                await Assert.That(t).IsEqualTo("+100");
            }

            {
                var v = new DoubleValue();
                v.InnerText = "+100";
                var v2 = v.Value;
                var t = v.InnerText;

                // Verify value and text
                await Assert.That(v2).IsEqualTo(100D);
                await Assert.That(t).IsEqualTo("+100");
            }
        }

        [Test]
        public async Task TestAssertInInnerTextOfDoubleValue()
        {
            var v = new DoubleValue();
            v.InnerText = "0.51200000000000001";
            var v2 = v.Value;
            var t = v.InnerText;

            // Verify value and text
            await Assert.That(v2).IsEqualTo(0.51200000000000001);
            await Assert.That(t).IsEqualTo("0.51200000000000001");
        }

        [Test]
        public async Task ExceptionForDuplicatedNsDeclarionWhenClosePackage()
        {
            using (var stream = GetStream(TestDataStorage.V2FxTestFiles.ForTestCase.Bug571679_Brownbag, true))
            using (var package = PresentationDocument.Open(stream, true))
            {
                Console.WriteLine("Opening file that contains duplicated namespace declarations...");
                Console.WriteLine("Part that contains duplicated namespace declarations /ppt/diagrams/data3.xml.");

                foreach (var part in package.DescendantParts().Where(p => p.IsReflectable()))
                {
                    await Assert.That(part.RootElement).IsNotNull();
                }
            }
        }

        [Test]
        [Arguments(0, 3)]
        [Arguments(1, 1)]
        [Arguments(2, 2)]
        [Arguments(3, 3)]
        [Arguments(1000, 3)]
        public async Task MaxNumberOfErrorsTest(int maxErrorCount, int expectedErrorCount)
        {
            using (var stream = GetStream(TestDataStorage.V2FxTestFiles.ForTestCase.Bug539654_529755))
            using (var package = SpreadsheetDocument.Open(stream, false))
            {
                var validator = new OpenXmlValidator(FileFormatVersions.Office2007)
                {
                    MaxNumberOfErrors = maxErrorCount,
                };

                var errors = validator.Validate(package);

                await Assert.That(errors.Count()).IsEqualTo(expectedErrorCount);
            }
        }

        [Test]
        public async Task ChangeRelationshipId()
        {
            using (var stream = GetStream(TestDataStorage.V2FxTestFiles.Bvt.Complex2005_12rtm, true))
            using (var package = WordprocessingDocument.Open(stream, true))
            {
                var container = package.DescendantParts().PickFirst(pc => pc.Parts.Count() > 1);
                var target = container.Parts.PickSecond();
                var part = target.OpenXmlPart;

                await Assert.That(container.GetIdOfPart(part)).IsNotNull();
                Assert.ThrowsExactly<ArgumentNullException>(() => container.ChangeIdOfPart(part, null));

                await Assert.That(container.GetIdOfPart(part)).IsNotNull();
                Assert.ThrowsExactly<ArgumentNullException>(() => container.ChangeIdOfPart(null, "newId"));

                // Change Id of Part } with Non-SubPart.
                Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => container.ChangeIdOfPart(container, "newId"));

                Assert.ThrowsExactly<ArgumentException>(() => container.ChangeIdOfPart(part, string.Empty));

                var oldId1 = container.GetIdOfPart(part);
                await Assert.That(oldId1).IsNotNull();
                Assert.ThrowsExactly<ArgumentException>(() => container.ChangeIdOfPart(part, oldId1));

                var newId1 = "newId1";
                await Assert.That(container.ChangeIdOfPart(part, newId1)).IsEqualTo(oldId1);

                var oldId2 = container.GetIdOfPart(part);
                await Assert.That(oldId2).IsEqualTo(newId1);

                var dupId = container.Parts.Where(p => p.RelationshipId != oldId2).Select(p => p.RelationshipId).FirstOrDefault();
                Assert.ThrowsExactly<ArgumentException>(() => container.ChangeIdOfPart(part, dupId));
            }
        }

        [Test]
        public async Task LoadCurrentElementTest()
        {
            using (var stream = GetStream(TestDataStorage.V2FxTestFiles.Bvt.Complex2005_12rtm, true))
            using (var package = WordprocessingDocument.Open(stream, true))
            {
                var part = package.DescendantParts().PickFirst(p => p.IsReflectable());

                using (var reader = OpenXmlReader.Create(part))
                {
                    if (reader.Read())
                    {
                        await Assert.That(reader.LoadCurrentElement()).IsNotNull();
                    }
                }
            }
        }

        [Test]
        public async Task LoadParagraphWithRedefinedPrefixTest()
        {
            Console.WriteLine("Constructing a Paragraph with rawxml...");
            var rawxml = "<w:p w:rsidR=\"006B669D\" w:rsidRDefault=\"006B669D\" w:rsidP=\"006B669D\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:myw=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" >\n"
                + "	<w12:r xmlns:w12=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" >\n"
                + "		<w:t xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xml:space=\"preserve\">This is the text in this paragraph. </w:t>\n"
                + "	</w12:r>\n"
                + "</w:p>\n";

            Console.WriteLine(rawxml);
            var para = new DocumentFormat.OpenXml.Wordprocessing.Paragraph(rawxml);
            await Assert.That(para.NamespaceDeclarations.Count()).IsEqualTo(2);
            var run = para.FirstChild;
            await Assert.That(run.NamespaceDeclarations).HasSingleItem();
            await Assert.That(run.Prefix).IsEqualTo("w12");
            await Assert.That(run.NamespaceUri).IsEqualTo(run.NamespaceDeclarations.ElementAt(0).Value);
            await Assert.That(para.NamespaceUri).IsEqualTo(run.NamespaceUri);
            var text = run.FirstChild;
            await Assert.That(text.NamespaceDeclarations).HasSingleItem();
            await Assert.That(text.Prefix).IsEqualTo("w");
            await Assert.That(text.NamespaceUri).IsEqualTo(text.NamespaceDeclarations.ElementAt(0).Value);
            await Assert.That(run.NamespaceUri).IsEqualTo(text.NamespaceUri);
            Console.WriteLine("OuterXml of Paragraph:\n{0}", para.OuterXml);
        }

        [Arguments(TestDataStorage.V2FxTestFiles.Bvt.Complex2005_12rtm)]
        [Arguments(TestDataStorage.V2FxTestFiles.Bvt.O12Typical)]
        [Arguments(TestDataStorage.V2FxTestFiles.Bvt.PerformanceEng)]
        [Test]
        public async Task NamespaceDeclarationForNewUnknownElement(string path)
        {
            Uri partUri;
            string hostPath;
            var prefix = "uns";
            var localname = "unknownEle";
            var namespaceUri = @"http://test.openxmlsdk.microsoft.com/unknownns1";

            using (var testfile = OpenFile(path, true))
            {
                using (var package = testfile.Open(true))
                {
                    var part = package.DescendantParts().Where(p => p.IsReflectable()).FirstOrDefault();
                    partUri = part.Uri;
                    var dom = part.RootElement;
                    var host = dom.Descendants<OpenXmlCompositeElement>().PickSecond();
                    hostPath = host.Path();

                    var unknown = new OpenXmlUnknownElement(prefix, localname, namespaceUri);
                    unknown = host.AppendChild(unknown);
                    var ns = unknown.NamespaceDeclarations.Where(kvp => kvp.Key == prefix && kvp.Value == namespaceUri).FirstOrDefault();

                    if (ns.Key is null)
                    {
                        ns = new KeyValuePair<string, string>(unknown.Prefix, unknown.NamespaceUri);
                    }

                    await Assert.That(ns.Key).IsEqualTo(prefix);
                    await Assert.That(ns.Value).IsEqualTo(namespaceUri);
                }

                using (var package = testfile.Open(false))
                {
                    var part = package.DescendantParts().Where(p => p.IsReflectable() && p.Uri == partUri).FirstOrDefault();
                    var dom = part.RootElement;
                    var host = dom.Descendants<OpenXmlCompositeElement>().Where(d => d.Path() == hostPath).FirstOrDefault();

                    var unknown = host.LastChild;
                    var ns = unknown.NamespaceDeclarations.Where(kvp => kvp.Key == prefix && kvp.Value == namespaceUri);

                    await Assert.That(ns.FirstOrDefault().Key).IsEqualTo(prefix);
                    await Assert.That(ns.FirstOrDefault().Value).IsEqualTo(namespaceUri);
                }
            }
        }
    }
}
