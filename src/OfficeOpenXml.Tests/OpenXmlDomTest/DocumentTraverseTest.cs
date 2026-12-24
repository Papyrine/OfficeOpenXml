// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests
{
    public class DocumentTraverseTest : OpenXmlDomTestBase
    {
        /// <summary>
        /// Traversing up the specified Document Part using Parent, Ancestors(), and Ancestors&ltT&gt Methods
        /// </summary>
        /// <typeparam name="T">the PartRootElement</typeparam>
        /// <param name="part">the openXmlPart which the root element existed on</param>
        /// <param name="root">the loaded part root element to be traversed</param>
        private async Task TestTraverseUp<T>(OpenXmlPart part, OpenXmlElement root)
            where T : OpenXmlElement
        {
            var uTagName = (Activator.CreateInstance(typeof(T)) as OpenXmlElement).LocalName;

            Console.WriteLine("retrieve last child of the root element in XElement");
            var xroot = ConvertToXElement(part, root);

            Console.WriteLine("Check if the parent returns correctly");
            await VerifyEqual(xroot.Parent, root.Parent, part);

            Console.WriteLine("check if Ancestors returns correctly");
            VerifyEqual(xroot.Ancestors(), root.Ancestors(), part);

            Console.WriteLine("Check if the Ancestors<T> returns correctly");
            Console.WriteLine("check if the Ancestors<OpenXmlElement> returns correctly");
            VerifyEqual(xroot.Ancestors(), root.Ancestors<OpenXmlElement>(), part);

            Console.WriteLine("check if the Ancestors<{0}> returns correctly", typeof(T).Name);
            VerifyEqual(xroot.Ancestors().Where(x => x.Name.LocalName == uTagName), root.Ancestors<T>(), part);
        }

        /// <summary>
        /// Traversing down the specified element using HasChildren, FirstChild, LastChild, ChildElements(), Descendants(), Elements()
        /// GetFirstChildOfType, and GetEnumerator methods
        /// </summary>
        /// <typeparam name="T">The specified child type need to be traversed</typeparam>
        /// <param name="part">the OpenXmlPart in which the element exists</param>
        /// <param name="root">the OpenXmlElement need to be traversed</param>
        private async Task TestTraverseDown<T>(OpenXmlPart part, OpenXmlElement root)
            where T : OpenXmlElement
        {
            var uTagName = (Activator.CreateInstance(typeof(T)) as OpenXmlElement).LocalName;
            var xroot = ConvertToXElement(part, root);

            Console.WriteLine(" ****** test HasChildren ******");
            Console.WriteLine("check if the hasChildren is correct");
            await Assert.That(root.HasChildren).IsEqualTo(xroot.HasElements);

            if (root.HasChildren)
            {
                var firstChild = root.FirstChild;
                var xfirstChild = xroot.Elements().ElementAt(0);

                Console.WriteLine(" ****** test FirstChild ******");
                Console.WriteLine("check if the first child retrieved is correct");
                await VerifyEqual(xfirstChild, ConvertToXElement(part, firstChild), null);

                Console.WriteLine(" ****** test LastChild ******");
                Console.WriteLine("check if the last child retrieved is correct");
                await VerifyEqual(xroot.Elements().Last(), ConvertToXElement(part, root.LastChild), null);

                Console.WriteLine(" ****** test ChildElements ******");
                Console.WriteLine("check if the children is returned correct");
                VerifyEqual(xroot.Elements(), root.ChildElements, part);

                Console.WriteLine(" ****** test Descendants ******");
                Console.WriteLine("check if the descendants if the first child returned are correct");
                VerifyEqual(xroot.Descendants(), root.Descendants(), part);

                Console.WriteLine(" ******test Elements<T> ******");
                Console.WriteLine("check if the Element<OpenXmlElement> returned are correct");
                VerifyEqual(xroot.Elements(), root.Elements<OpenXmlElement>(), part);

                Console.WriteLine("check if the Element<{0}> returned are correct", typeof(T).Name);
                VerifyEqual(xroot.Elements().Where(x => x.Name.LocalName == uTagName), root.Elements<T>(), part);

                Console.WriteLine(" ****** test Descendants<T> ******");
                Console.WriteLine("check if the Descendants<OpenXmlElement> of the first child are returned correctly");
                VerifyEqual(xroot.Descendants(), root.Descendants<OpenXmlElement>(), part);

                Console.WriteLine("check if the Descendants<{0}> returned are correct", typeof(T).Name);
                VerifyEqual(xroot.Descendants().Where(x => x.Name.LocalName == uTagName), root.Descendants<T>(), part);

                Console.WriteLine(" ****** test GetFirstChildOfType<T> ******");
                Console.WriteLine("check if the GetFirstChild<OpenXmlElement> returns the first child element");
                await VerifyEqual(xroot.Elements().First(), ConvertToXElement(part, root.GetFirstChild<OpenXmlElement>()), null);

                Console.WriteLine("check if the GetFirstChild<{0}> returns the correct result", typeof(T).Name);
                await VerifyEqual(xroot.Elements().Where(x => x.Name.LocalName == uTagName).First(), ConvertToXElement(part, root.GetFirstChild<T>()), null);

                Console.WriteLine(" ****** test GetEnumerator() ******");
                Console.WriteLine("check if the GetEnumerator returns the correct result");
                VerifyEqual(xroot.Elements(), root, part);

                Console.WriteLine("***** test IsBefore() ******");
                foreach (var element in root.Descendants())
                {
                    if (root.FirstChild == element)
                    {
                        await Assert.That(root.FirstChild.IsBefore(element)).IsFalse().Because("Expect: False <> Actual: True");
                        await Assert.That(root.FirstChild.IsAfter(element)).IsFalse().Because("Expect: False <> Actual: True");
                    }
                    else
                    {
                        await Assert.That(root.FirstChild.IsBefore(element)).IsTrue().Because("Expect: True <> Actual: False");
                        await Assert.That(root.FirstChild.IsAfter(element)).IsFalse().Because("Expect: False <> Actual: True");
                    }
                }

                Console.WriteLine("****** test IsAfter() ******");
                foreach (var element in root.Elements())
                {
                    if (element == root.LastChild)
                    {
                        await Assert.That(root.LastChild.IsAfter(element)).IsFalse().Because("Expect: False <> Actual: True");
                        await Assert.That(root.LastChild.IsBefore(element)).IsFalse().Because("Expect: False <> Actual: True");
                    }
                    else
                    {
                        await Assert.That(root.LastChild.IsAfter(element)).IsTrue().Because("Expect: True <> Actual: False");
                        await Assert.That(root.LastChild.IsBefore(element)).IsFalse().Because("Expect: False <> Actual: True");
                    }
                }
            }
            else
            {
                Console.WriteLine("Warning: No Children exists");
            }
        }

        /// <summary>
        /// Traversing siblings of the specified element using PreviousSibling, PreviousSibling &lt T &gt
        /// NextSibling, NextSibling&ltT&gt, ElementsBefore, ElementsAfter, IsBefore, IsAfter"/>
        /// </summary>
        /// <typeparam name="T">Type of the sibling used by generic traversing method</typeparam>
        /// <param name="part">the OpenXmlPart in which the element exists</param>
        /// <param name="element">the OpenXmlElement need to be traversed</param>
        private async Task TestTraverseSibling<T>(OpenXmlPart part, OpenXmlElement element)
            where T : OpenXmlElement
        {
            var uTagName = (Activator.CreateInstance(typeof(T)) as OpenXmlElement).LocalName;

            var walker = element;
            var xele = ConvertToXElement(part, element);
            var xwalker = xele;

            Console.WriteLine("****** test ElementsAfter ******");
            VerifyEqual(xwalker.ElementsAfterSelf(), walker.ElementsAfter(), part);

            Console.WriteLine("****** test NextSibling ******");
            Console.WriteLine("check if the nextSibling returns correctly");

            while (xwalker.NextNode is not null && walker.NextSibling() is not null)
            {
                xwalker = xwalker.ElementsAfterSelf().First();
                walker = walker.NextSibling();

                await VerifyEqual(xwalker, walker, part);
            }

            if (xwalker.NextNode is null && walker.NextSibling() is null)
            {
                Console.WriteLine("check if the current element is the last sibling of the original element");
                await VerifyEqual(xele.Parent.Elements().Last(), walker, part);

                Console.WriteLine("All next siblings have been retrieved correctly");
            }
            else
            {
                Assert.Fail("nextSibling doesn't return correctly");
            }

            Console.WriteLine("****** test ElementsBefore ******");
            VerifyEqual(xwalker.ElementsBeforeSelf(), walker.ElementsBefore(), part);

            Console.WriteLine("****** test PreviousSibling ******");
            while (xwalker.PreviousNode is not null && walker.PreviousSibling() is not null)
            {
                xwalker = xwalker.ElementsBeforeSelf().Last();
                walker = walker.PreviousSibling();
                await VerifyEqual(xwalker, walker, part);
            }

            if (xwalker.PreviousNode is null && walker.PreviousSibling() is null)
            {
                Console.WriteLine("check if the current element is the first sibling of the original element");
                await VerifyEqual(xele.Parent.Elements().First(), walker, part);

                Console.WriteLine("All Previous siblings have been retrieved correctly");
            }
            else
            {
                Assert.Fail("PreviousSibling doesn't return correctly");
            }

            Console.WriteLine("****** test NextSibling<OpenXmlElement> ******");

            while (xwalker.NextNode is not null && walker.NextSibling() is not null)
            {
                xwalker = xwalker.ElementsAfterSelf().First();
                walker = walker.NextSibling<OpenXmlElement>();

                await VerifyEqual(xwalker, walker, part);
            }

            if (xwalker.NextNode is null && walker.NextSibling() is null)
            {
                Console.WriteLine("check if the current element is the last sibling of the original element");
                await VerifyEqual(xele.Parent.Elements().Last(), walker, part);

                Console.WriteLine("All next siblings have been retrieved correctly");
            }
            else
            {
                Assert.Fail("nextSibling doesn't return correctly");
            }

            Console.WriteLine("****** test PreviousSibling<OpenXmlElement>() ******");
            while (xwalker.PreviousNode is not null && walker.PreviousSibling<OpenXmlElement>() is not null)
            {
                xwalker = xwalker.ElementsBeforeSelf().Last();
                walker = walker.PreviousSibling<OpenXmlElement>();
                await VerifyEqual(xwalker, walker, part);
            }

            if (xwalker.PreviousNode is null && walker.PreviousSibling<OpenXmlElement>() is null)
            {
                Console.WriteLine("check if the current element is the first sibling of the original element");
                await VerifyEqual(xele.Parent.Elements().First(), walker, part);

                Console.WriteLine("All Previous siblings have been retrieved correctly");
            }
            else
            {
                Assert.Fail("PreviousSibling doesn't return correctly");
            }

            Console.WriteLine("****** test NextSibling<{0}> ******", typeof(T).Name);
            while (xwalker.ElementsAfterSelf().Where(x => x.Name.LocalName == uTagName).Any() && walker.NextSibling<T>() is not null)
            {
                xwalker = xwalker.ElementsAfterSelf().Where(x => x.Name.LocalName == uTagName).First();
                walker = walker.NextSibling<T>();

                await VerifyEqual(xwalker, walker, part);
            }

            Console.WriteLine("****** test PreviousSibling<{0}>() ******", typeof(T).Name);
            while (xwalker.ElementsBeforeSelf().Where(x => x.Name.LocalName == uTagName).Any() && walker.PreviousSibling<T>() is not null)
            {
                xwalker = xwalker.ElementsBeforeSelf().Where(x => x.Name.LocalName == uTagName).Last();
                walker = walker.PreviousSibling<T>();
                await VerifyEqual(xwalker, walker, part);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AutoSpaceDE)]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.Empty)]
        public async Task TraverseWordDocument(string path)
        {
            // description = " Case ID: 75567, 75568, 75505, 75506, 76083, 76084";
            using (var file = TestAssets.GetStream(path))
            using (var doc = WordprocessingDocument.Open(file, false))
            {
                Console.WriteLine("<<<<<<<<<<<<< Traverse MainDocumentPart >>>>>>>>>>>>");

                Console.WriteLine("<<<<<<<<<<<< Traverse Down >>>>>>>>>>>>>>");
                Console.WriteLine("      <<<<<< traversing Body >>>>>>");
                var body = doc.MainDocumentPart.Document.GetFirstChild<Body>();
                await TestTraverseDown<Paragraph>(doc.MainDocumentPart, body);

                Console.WriteLine("      <<<<<< traversing Paragraph >>>>>>");
                await TestTraverseDown<DocumentFormat.OpenXml.Wordprocessing.Run>(doc.MainDocumentPart, body.GetFirstChild<Paragraph>());

                Console.WriteLine("<<<<<<<<<<<< Traverse Up >>>>>>>>>>>>>>");
                await TestTraverseUp<Paragraph>(doc.MainDocumentPart, body.LastChild);

                Console.WriteLine("<<<<<<<<<<<< Traverse Sibling >>>>>>>>>>>");
                await TestTraverseSibling<Paragraph>(doc.MainDocumentPart, body.FirstChild);

                Console.WriteLine("<<<<<<<<<<<<< Traverse Non-MainDocumentPart >>>>>>>>>>>>");

                Console.WriteLine("<<<<<<<<<<<< Traverse Down >>>>>>>>>>>>>>");
                await TestTraverseDown<Style>(doc.MainDocumentPart.StyleDefinitionsPart, doc.MainDocumentPart.StyleDefinitionsPart.Styles);

                Console.WriteLine("<<<<<<<<<<<< Traverse Up >>>>>>>>>>>>>>");
                await TestTraverseUp<Style>(doc.MainDocumentPart.StyleDefinitionsPart, doc.MainDocumentPart.StyleDefinitionsPart.Styles.LastChild);

                Console.WriteLine("<<<<<<<<<<<< Traverse Sibling >>>>>>>>>>>");
                await TestTraverseSibling<Style>(doc.MainDocumentPart.StyleDefinitionsPart, doc.MainDocumentPart.StyleDefinitionsPart.Styles.FirstChild);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.SharedWorkbook)]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.SheetData)]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.SheetViewsFSB)]
        public async Task TraverseSpreadSheetDocument(string path)
        {
            using (var file = TestAssets.GetStream(path))
            using (var excel = SpreadsheetDocument.Open(file, false))
            {
                Console.WriteLine("<<<<<<<<<<<<< Traverse WorkBookPart >>>>>>>>>>>>");
                Console.WriteLine("   <<<<<<< Traverse Down >>>>>>>>");
                Console.WriteLine(" <<<<<< traversing WorkBook >>>>>>");
                await TestTraverseDown<Sheets>(excel.WorkbookPart, excel.WorkbookPart.Workbook);

                Console.WriteLine(" <<<<<< traversing Sheets >>>>>>");
                await TestTraverseDown<Sheet>(excel.WorkbookPart, excel.WorkbookPart.Workbook.GetFirstChild<Sheets>());

                Console.WriteLine("   <<<<<<< Traverse Up >>>>>>>>> ");
                await TestTraverseUp<Sheets>(excel.WorkbookPart, excel.WorkbookPart.Workbook.LastChild);

                Console.WriteLine("  <<<<<< Traverse Sibling  >>>>>>");
                await TestTraverseSibling<Sheets>(excel.WorkbookPart, excel.WorkbookPart.Workbook.FirstChild);

                Console.WriteLine("<<<<<<<<<<<<< Traverse Non-WorkBookPart >>>>>>>>>>>>");
                Console.WriteLine("   <<<<<<< Traverse Down >>>>>>>>");
                Console.WriteLine(" <<<<<< traversing WorkSheet >>>>>>");
                await TestTraverseDown<SheetData>(excel.WorkbookPart.WorksheetParts.First(), excel.WorkbookPart.WorksheetParts.First().Worksheet);

                Console.WriteLine(" <<<<<< traversing SheetData >>>>>>");
                await TestTraverseDown<Row>(excel.WorkbookPart.WorksheetParts.First(), excel.WorkbookPart.WorksheetParts.First().Worksheet.GetFirstChild<SheetData>());

                Console.WriteLine("   <<<<<<< Traverse Up >>>>>>>>> ");
                await TestTraverseUp<SheetData>(excel.WorkbookPart.WorksheetParts.First(), excel.WorkbookPart.WorksheetParts.First().Worksheet.LastChild);

                Console.WriteLine("  <<<<<< Traverse Sibling  >>>>>>");
                await TestTraverseSibling<Sheets>(excel.WorkbookPart.WorksheetParts.First(), excel.WorkbookPart.WorksheetParts.First().Worksheet.FirstChild);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInbyletterpptx)]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charspptx)]
        public async Task TraversePPTDocument(string path)
        {
            using (var file = TestAssets.GetStream(path))
            using (var ppt = PresentationDocument.Open(file, false))
            {
                Console.WriteLine("<<<<<<<<<<<<< Traverse PresentationPart >>>>>>>>>>>>");
                Console.WriteLine("   <<<<<<< Traverse Down >>>>>>>>");
                Console.WriteLine(" <<<<<< traversing Presentation >>>>>>");
                await TestTraverseDown<SlideIdList>(ppt.PresentationPart, ppt.PresentationPart.Presentation);

                Console.WriteLine(" <<<<<< traversing SlideIdList >>>>>>");
                await TestTraverseDown<SlideId>(ppt.PresentationPart, ppt.PresentationPart.Presentation.GetFirstChild<SlideIdList>());

                Console.WriteLine("   <<<<<<< Traverse Up >>>>>>>>> ");
                await TestTraverseUp<SlideIdList>(ppt.PresentationPart, ppt.PresentationPart.Presentation.LastChild);

                Console.WriteLine("  <<<<<< Traverse Sibling  >>>>>>");
                await TestTraverseSibling<SlideIdList>(ppt.PresentationPart, ppt.PresentationPart.Presentation.FirstChild);

                Console.WriteLine("<<<<<<<<<<<<< Traverse Non-PresentationPart >>>>>>>>>>>>");
                Console.WriteLine("   <<<<<<< Traverse Down >>>>>>>>");
                Console.WriteLine(" <<<<<< traversing Slide  >>>>>>");
                await TestTraverseDown<CommonSlideData>(ppt.PresentationPart.SlideParts.First(), ppt.PresentationPart.SlideParts.First().Slide);

                Console.WriteLine("   <<<<<<< Traverse Up >>>>>>>>> ");
                await TestTraverseUp<CommonSlideData>(ppt.PresentationPart.SlideParts.First(), ppt.PresentationPart.SlideParts.First().Slide.LastChild);

                Console.WriteLine("  <<<<<< Traverse Sibling  >>>>>>");
                await TestTraverseSibling<CommonSlideData>(ppt.PresentationPart.SlideParts.First(), ppt.PresentationPart.SlideParts.First().Slide.FirstChild);
            }
        }
    }
}
