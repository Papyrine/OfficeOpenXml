// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Presentation;
using OfficeOpenXml.Spreadsheet;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests;

public class DocumentTraverseTest : OpenXmlDomTestBase
{
    /// <summary>
    /// Traversing up the specified Document Part using Parent, Ancestors(), and Ancestors&ltT&gt Methods
    /// </summary>
    /// <typeparam name="T">the PartRootElement</typeparam>
    /// <param name="part">the openXmlPart which the root element existed on</param>
    /// <param name="root">the loaded part root element to be traversed</param>
    async Task TestTraverseUp<T>(OpenXmlPart part, OpenXmlElement root)
        where T : OpenXmlElement
    {
        var uTagName = ((OpenXmlElement) Activator.CreateInstance(typeof(T))!).LocalName;

        var xroot = ConvertToXElement(part, root);

        await VerifyEqual(xroot.Parent!, root.Parent!, part);

        VerifyEqual(xroot.Ancestors(), root.Ancestors(), part);

        VerifyEqual(xroot.Ancestors(), root.Ancestors<OpenXmlElement>(), part);

        VerifyEqual(xroot.Ancestors().Where(x => x.Name.LocalName == uTagName), root.Ancestors<T>(), part);
    }

    /// <summary>
    /// Traversing down the specified element using HasChildren, FirstChild, LastChild, ChildElements(), Descendants(), Elements()
    /// GetFirstChildOfType, and GetEnumerator methods
    /// </summary>
    /// <typeparam name="T">The specified child type need to be traversed</typeparam>
    /// <param name="part">the OpenXmlPart in which the element exists</param>
    /// <param name="root">the OpenXmlElement need to be traversed</param>
    async Task TestTraverseDown<T>(OpenXmlPart part, OpenXmlElement root)
        where T : OpenXmlElement
    {
        var uTagName = ((OpenXmlElement) Activator.CreateInstance(typeof(T))!).LocalName;
        var xroot = ConvertToXElement(part, root);

        await Assert.That(root.HasChildren).IsEqualTo(xroot.HasElements);

        if (root.HasChildren)
        {
            var firstChild = root.FirstChild;
            var xfirstChild = xroot.Elements().ElementAt(0);

            await VerifyEqual(xfirstChild, ConvertToXElement(part, firstChild!), null);

            await VerifyEqual(xroot.Elements().Last(), ConvertToXElement(part, root.LastChild!), null);

            VerifyEqual(xroot.Elements(), root.ChildElements, part);

            VerifyEqual(xroot.Descendants(), root.Descendants(), part);

            VerifyEqual(xroot.Elements(), root.Elements<OpenXmlElement>(), part);

            VerifyEqual(xroot.Elements().Where(x => x.Name.LocalName == uTagName), root.Elements<T>(), part);

            VerifyEqual(xroot.Descendants(), root.Descendants<OpenXmlElement>(), part);

            VerifyEqual(xroot.Descendants().Where(x => x.Name.LocalName == uTagName), root.Descendants<T>(), part);

            await VerifyEqual(xroot.Elements().First(), ConvertToXElement(part, root.GetFirstChild<OpenXmlElement>()!), null);

            await VerifyEqual(xroot.Elements().Where(x => x.Name.LocalName == uTagName).First(), ConvertToXElement(part, root.GetFirstChild<T>()!), null);

            VerifyEqual(xroot.Elements(), root, part);

            foreach (var element in root.Descendants())
            {
                if (root.FirstChild == element)
                {
                    await Assert.That(root.FirstChild.IsBefore(element)).IsFalse().Because("Expect: False <> Actual: True");
                    await Assert.That(root.FirstChild.IsAfter(element)).IsFalse().Because("Expect: False <> Actual: True");
                }
                else
                {
                    await Assert.That(root.FirstChild!.IsBefore(element)).IsTrue().Because("Expect: True <> Actual: False");
                    await Assert.That(root.FirstChild.IsAfter(element)).IsFalse().Because("Expect: False <> Actual: True");
                }
            }

            foreach (var element in root.Elements())
            {
                if (element == root.LastChild)
                {
                    await Assert.That(root.LastChild.IsAfter(element)).IsFalse().Because("Expect: False <> Actual: True");
                    await Assert.That(root.LastChild.IsBefore(element)).IsFalse().Because("Expect: False <> Actual: True");
                }
                else
                {
                    await Assert.That(root.LastChild!.IsAfter(element)).IsTrue().Because("Expect: True <> Actual: False");
                    await Assert.That(root.LastChild.IsBefore(element)).IsFalse().Because("Expect: False <> Actual: True");
                }
            }
        }
    }

    /// <summary>
    /// Traversing siblings of the specified element using PreviousSibling, PreviousSibling &lt T &gt
    /// NextSibling, NextSibling&ltT&gt, ElementsBefore, ElementsAfter, IsBefore, IsAfter"/>
    /// </summary>
    /// <typeparam name="T">Type of the sibling used by generic traversing method</typeparam>
    /// <param name="part">the OpenXmlPart in which the element exists</param>
    /// <param name="element">the OpenXmlElement need to be traversed</param>
    async Task TestTraverseSibling<T>(OpenXmlPart part, OpenXmlElement element)
        where T : OpenXmlElement
    {
        var uTagName = ((OpenXmlElement) Activator.CreateInstance(typeof(T))!).LocalName;

        var walker = element;
        var xele = ConvertToXElement(part, element);
        var xwalker = xele;

        VerifyEqual(xwalker.ElementsAfterSelf(), walker.ElementsAfter(), part);

        while (xwalker.NextNode is not null && walker!.NextSibling() is not null)
        {
            xwalker = xwalker.ElementsAfterSelf().First();
            walker = walker.NextSibling();

            await VerifyEqual(xwalker, walker!, part);
        }

        if (xwalker.NextNode is null && walker!.NextSibling() is null)
        {
            await VerifyEqual(xele.Parent!.Elements().Last(), walker, part);
        }
        else
        {
            Assert.Fail("nextSibling doesn't return correctly");
        }

        VerifyEqual(xwalker.ElementsBeforeSelf(), walker!.ElementsBefore(), part);

        while (xwalker.PreviousNode is not null && walker!.PreviousSibling() is not null)
        {
            xwalker = xwalker.ElementsBeforeSelf().Last();
            walker = walker.PreviousSibling();
            await VerifyEqual(xwalker, walker!, part);
        }

        if (xwalker.PreviousNode is null && walker!.PreviousSibling() is null)
        {
            await VerifyEqual(xele.Parent!.Elements().First(), walker, part);
        }
        else
        {
            Assert.Fail("PreviousSibling doesn't return correctly");
        }

        while (xwalker.NextNode is not null && walker!.NextSibling() is not null)
        {
            xwalker = xwalker.ElementsAfterSelf().First();
            walker = walker.NextSibling<OpenXmlElement>();

            await VerifyEqual(xwalker, walker!, part);
        }

        if (xwalker.NextNode is null && walker!.NextSibling() is null)
        {
            await VerifyEqual(xele.Parent!.Elements().Last(), walker, part);
        }
        else
        {
            Assert.Fail("nextSibling doesn't return correctly");
        }

        while (xwalker.PreviousNode is not null && walker!.PreviousSibling<OpenXmlElement>() is not null)
        {
            xwalker = xwalker.ElementsBeforeSelf().Last();
            walker = walker.PreviousSibling<OpenXmlElement>();
            await VerifyEqual(xwalker, walker!, part);
        }

        if (xwalker.PreviousNode is null && walker!.PreviousSibling<OpenXmlElement>() is null)
        {
            await VerifyEqual(xele.Parent!.Elements().First(), walker, part);
        }
        else
        {
            Assert.Fail("PreviousSibling doesn't return correctly");
        }

        while (xwalker.ElementsAfterSelf().Where(x => x.Name.LocalName == uTagName).Any() && walker!.NextSibling<T>() is not null)
        {
            xwalker = xwalker.ElementsAfterSelf().Where(x => x.Name.LocalName == uTagName).First();
            walker = walker.NextSibling<T>();

            await VerifyEqual(xwalker, walker!, part);
        }

        while (xwalker.ElementsBeforeSelf().Where(x => x.Name.LocalName == uTagName).Any() && walker!.PreviousSibling<T>() is not null)
        {
            xwalker = xwalker.ElementsBeforeSelf().Where(x => x.Name.LocalName == uTagName).Last();
            walker = walker.PreviousSibling<T>();
            await VerifyEqual(xwalker, walker!, part);
        }
    }

    [Test]
    [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
    [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AutoSpaceDE)]
    [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.Empty)]
    public async Task TraverseWordDocument(string path)
    {
        // description = " Case ID: 75567, 75568, 75505, 75506, 76083, 76084";
        using var file = TestAssets.GetStream(path);
        using var doc = WordprocessingDocument.Open(file, false);

        var body = doc.MainDocumentPart!.Document!.GetFirstChild<Body>()!;
        await TestTraverseDown<Paragraph>(doc.MainDocumentPart, body);

        await TestTraverseDown<Wordprocessing.Run>(doc.MainDocumentPart, body.GetFirstChild<Paragraph>()!);

        await TestTraverseUp<Paragraph>(doc.MainDocumentPart, body.LastChild!);

        await TestTraverseSibling<Paragraph>(doc.MainDocumentPart, body.FirstChild!);

        await TestTraverseDown<Style>(doc.MainDocumentPart.StyleDefinitionsPart!, doc.MainDocumentPart.StyleDefinitionsPart!.Styles!);

        await TestTraverseUp<Style>(doc.MainDocumentPart.StyleDefinitionsPart, doc.MainDocumentPart.StyleDefinitionsPart.Styles!.LastChild!);

        await TestTraverseSibling<Style>(doc.MainDocumentPart.StyleDefinitionsPart, doc.MainDocumentPart.StyleDefinitionsPart.Styles.FirstChild!);
    }

    [Test]
    [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.SharedWorkbook)]
    [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.SheetData)]
    [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.SheetViewsFSB)]
    public async Task TraverseSpreadSheetDocument(string path)
    {
        using var file = TestAssets.GetStream(path);
        using var excel = SpreadsheetDocument.Open(file, false);
        await TestTraverseDown<Sheets>(excel.WorkbookPart!, excel.WorkbookPart!.Workbook!);

        await TestTraverseDown<Sheet>(excel.WorkbookPart, excel.WorkbookPart.Workbook!.GetFirstChild<Sheets>()!);

        await TestTraverseUp<Sheets>(excel.WorkbookPart, excel.WorkbookPart.Workbook.LastChild!);

        await TestTraverseSibling<Sheets>(excel.WorkbookPart, excel.WorkbookPart.Workbook.FirstChild!);

        await TestTraverseDown<SheetData>(excel.WorkbookPart.WorksheetParts.First(), excel.WorkbookPart.WorksheetParts.First().Worksheet!);

        await TestTraverseDown<Row>(excel.WorkbookPart.WorksheetParts.First(), excel.WorkbookPart.WorksheetParts.First().Worksheet!.GetFirstChild<SheetData>()!);

        await TestTraverseUp<SheetData>(excel.WorkbookPart.WorksheetParts.First(), excel.WorkbookPart.WorksheetParts.First().Worksheet!.LastChild!);

        await TestTraverseSibling<Sheets>(excel.WorkbookPart.WorksheetParts.First(), excel.WorkbookPart.WorksheetParts.First().Worksheet!.FirstChild!);
    }

    [Test]
    [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
    [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInbyletterpptx)]
    [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charspptx)]
    public async Task TraversePPTDocument(string path)
    {
        using var file = TestAssets.GetStream(path);
        using var ppt = PresentationDocument.Open(file, false);
        await TestTraverseDown<SlideIdList>(ppt.PresentationPart!, ppt.PresentationPart!.Presentation!);

        await TestTraverseDown<SlideId>(ppt.PresentationPart, ppt.PresentationPart.Presentation!.GetFirstChild<SlideIdList>()!);

        await TestTraverseUp<SlideIdList>(ppt.PresentationPart, ppt.PresentationPart.Presentation.LastChild!);

        await TestTraverseSibling<SlideIdList>(ppt.PresentationPart, ppt.PresentationPart.Presentation.FirstChild!);

        await TestTraverseDown<CommonSlideData>(ppt.PresentationPart.SlideParts.First(), ppt.PresentationPart.SlideParts.First().Slide!);

        await TestTraverseUp<CommonSlideData>(ppt.PresentationPart.SlideParts.First(), ppt.PresentationPart.SlideParts.First().Slide!.LastChild!);

        await TestTraverseSibling<CommonSlideData>(ppt.PresentationPart.SlideParts.First(), ppt.PresentationPart.SlideParts.First().Slide!.FirstChild!);
    }
}
