// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests
{
    public class OpenXmlCompositeElementTestClass : OpenXmlDomTestBase
    {
        public static IEnumerable<string> GetPowerPointDocuments()
        {
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charspptx;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInbyletterpptx;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withShadow_100charsAnimationFlyInallatoncepptx;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withShadow_100charsAnimationFlyInbyletterpptx;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withShadow_100charspptx;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withShadow_200charsAnimationFlyInallatoncepptx;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withShadow_200charspptx;
        }

        public static IEnumerable<string> GetSpreadsheetDocuments()
        {
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.SharedWorkbook;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.SheetData;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.SheetViewsFSB;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.SST;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.Styles;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.Table;
        }

        public static IEnumerable<string> GetWordprocessingDocuments()
        {
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AutoSpaceDE;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.Empty;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.Para;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.ParagraphDoc;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.ParagraphAlignment;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.ParagraphLineSpace;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.ParagraphSpaceInLine;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.SectionBreak;
            yield return TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.Temp;
        }

        #region Elements

        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        [Test]
        public async Task DummyObjectForEmptyChildElementsTest(string path)
        {
            using (var file = TestAssets.OpenFile(path, false))
            using (var package = file.Open(false))
            {
                var part = package.DescendantParts().Where(p => p.IsReflectable()).FirstOrDefault();
                var dom = part.RootElement;
                var e1 = dom.Descendants().Where(d => !d.HasChildren).PickSecond();
                var e2 = dom.Descendants().Where(d => !d.HasChildren).PickFirst(d => d != e1);
                await Assert.That(e2.ChildElements).IsEquivalentTo(e1.ChildElements, CollectionOrdering.Matching);
            }
        }

        #endregion Elements

        #region Append Collection

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task AppendArrayPPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await AppendCollectionOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextBody, AppendCollectionType.Array);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task AppendArrayXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await AppendCollectionOnFile(testfile, GetFirstSheetPart, GetSheetData, source, GetFirstSheetPart, GetSheetData, AppendCollectionType.Array);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task AppendIEnumerableTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await AppendCollectionOnFile(testfile, GetMainPart, GetBody, source, GetMainPart, GetAnyComposite, AppendCollectionType.IEnumerable);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task AppendIEnumerablePPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await AppendCollectionOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetAnyComposite, AppendCollectionType.IEnumerable);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task AppendIEnumerableXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await AppendCollectionOnFile(testfile, GetFirstSheetPart, GetSheetData, source, GetFirstSheetPart, GetSheetData, AppendCollectionType.IEnumerable);
            }
        }

        #endregion Append Collection

        #region Pend Operations

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task AppendChildTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await PendTestOnFile(testfile, GetMainPart, GetBody, source, GetMainPart, GetBody, PendType.Append);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task AppendChildPPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await PendTestOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextBody, PendType.Append);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task AppendChildXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await PendTestOnFile(testfile, GetFirstSheetPart, GetSheetData, source, GetFirstSheetPart, GetSheetData, PendType.Append);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task PreppendChildTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await PendTestOnFile(testfile, GetMainPart, GetBody, source, GetMainPart, GetBody, PendType.Prepend);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task PreppendChildPPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await PendTestOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextBody, PendType.Prepend);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task PreppendChildXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await PendTestOnFile(testfile, GetFirstSheetPart, GetSheetData, source, GetFirstSheetPart, GetSheetData, PendType.Prepend);
            }
        }

        #endregion Pend Operations

        #region Insert Before/After

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task InsertBeforeTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await InsertTestOnFile(testfile, GetMainPart, GetBody, source, GetMainPart, GetTextParagraph, GetFirstChild, InsertType.Before);
                await InsertTestOnFile(testfile, GetMainPart, GetBody, source, GetMainPart, GetTextParagraph, GetLastChild, InsertType.Before);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task InsertBeforePPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await InsertTestOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextParagraph, GetFirstChild, InsertType.Before);
                await InsertTestOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextParagraph, GetLastChild, InsertType.Before);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task InsertBeforeXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await InsertTestOnFile(testfile, GetLastSheetPart, GetSheetData, source, GetLastSheetPart, GetSheetDataRow, GetFirstChild, InsertType.Before);
                await InsertTestOnFile(testfile, GetLastSheetPart, GetSheetData, source, GetLastSheetPart, GetSheetDataRow, GetLastChild, InsertType.Before);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task InsertAfterTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await InsertTestOnFile(testfile, GetMainPart, GetBody, source, GetMainPart, GetTextParagraph, GetLastChild, InsertType.After);
                await InsertTestOnFile(testfile, GetMainPart, GetBody, source, GetMainPart, GetTextParagraph, GetFirstChild, InsertType.After);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task InsertAfterPPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await InsertTestOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextParagraph, GetFirstChild, InsertType.After);
                await InsertTestOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextParagraph, GetLastChild, InsertType.After);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task InsertAfterXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await InsertTestOnFile(testfile, GetLastSheetPart, GetSheetData, source, GetLastSheetPart, GetSheetDataRow, GetFirstChild, InsertType.After);
                await InsertTestOnFile(testfile, GetLastSheetPart, GetSheetData, source, GetLastSheetPart, GetSheetDataRow, GetLastChild, InsertType.After);
            }
        }

        #endregion Insert Before/After

        #region InsertAt

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task InsertAtTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await InsertAtOnFile(testfile, GetMainPart, GetBody, source, GetMainPart, GetTextParagraph, InsertAtPosition.AnyValid);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task InsertAtPPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await InsertAtOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextParagraph, InsertAtPosition.AnyValid);
                await InsertAtOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextParagraph, InsertAtPosition.AsFirst);
                await InsertAtOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextParagraph, InsertAtPosition.NextToFirst);
                await InsertAtOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextParagraph, InsertAtPosition.NextToLast);
                await InsertAtOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextParagraph, InsertAtPosition.AsLast);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task InsertAtXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await InsertAtOnFile(testfile, GetFirstSheetPart, GetSheetData, source, GetLastSheetPart, GetSheetDataRow, InsertAtPosition.AnyValid);
                await InsertAtOnFile(testfile, GetFirstSheetPart, GetSheetData, source, GetLastSheetPart, GetSheetDataRow, InsertAtPosition.AsFirst);
                await InsertAtOnFile(testfile, GetFirstSheetPart, GetSheetData, source, GetLastSheetPart, GetSheetDataRow, InsertAtPosition.NextToFirst);
                await InsertAtOnFile(testfile, GetFirstSheetPart, GetSheetData, source, GetLastSheetPart, GetSheetDataRow, InsertAtPosition.NextToLast);
                await InsertAtOnFile(testfile, GetFirstSheetPart, GetSheetData, source, GetLastSheetPart, GetSheetDataRow, InsertAtPosition.AsLast);
            }
        }

        #endregion InsertAt

        #region Insert Before/After Self

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task InsertRelativeTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await InsertRelativeOnFile(testfile, GetMainPart, GetBody, source, GetMainPart, GetTextParagraph, InsertRel.AfterSelf);
                await InsertRelativeOnFile(testfile, GetMainPart, GetBody, source, GetMainPart, GetTextParagraph, InsertRel.BeforeSelf);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task InsertRelativePPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await InsertRelativeOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextParagraph, InsertRel.AfterSelf);
                await InsertRelativeOnFile(testfile, GetSlidePart, GetSlideTextBody, source, GetSlidePart, GetSlideTextParagraph, InsertRel.BeforeSelf);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task InsertRelativeXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await InsertRelativeOnFile(testfile, GetFirstSheetPart, GetSheetData, source, GetLastSheetPart, GetSheetDataRow, InsertRel.AfterSelf);
                await InsertRelativeOnFile(testfile, GetFirstSheetPart, GetSheetData, source, GetLastSheetPart, GetSheetDataRow, InsertRel.BeforeSelf);
            }
        }

        #endregion Insert Before/After Self

        #region RemoveAllChildren

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task RemoveAllChildrenTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveAllChildrenOnFile(testfile, GetMainPart, GetElementWithoutChildren);
                await RemoveAllChildrenOnFile(testfile, GetMainPart, GetElementWithChildren);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task RemoveAllChildrenPPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveAllChildrenOnFile(testfile, GetSlidePart, GetElementWithChildren);
                await RemoveAllChildrenOnFile(testfile, GetSlidePart, GetElementWithoutChildren);
                await RemoveAllChildrenOnFile(testfile, GetSlidePart, GetFirstChild);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task RemoveAllChildrenXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveAllChildrenOnFile(testfile, GetLastSheetPart, GetElementWithChildren);
                await RemoveAllChildrenOnFile(testfile, GetLastSheetPart, GetElementWithoutChildren);
                await RemoveAllChildrenOnFile(testfile, GetLastSheetPart, GetFirstChild);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task RemoveAllTypedChildrenTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveAllTypedChildrenOnFile(testfile, GetMainPart, GetAnyWithLeafAndCompositeChild, typeof(OpenXmlCompositeElement));
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task RemoveAllTypedChildrenPPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveAllTypedChildrenOnFile(testfile, GetSlidePart, GetAnyWithLeafAndCompositeChild, typeof(OpenXmlCompositeElement));
                await RemoveAllTypedChildrenOnFile(testfile, GetSlidePart, GetAnyWithLeafAndCompositeChild, typeof(OpenXmlLeafElement));
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task RemoveAllTypedChildrenXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveAllTypedChildrenOnFile(testfile, GetLastSheetPart, GetAnyWithCompositeChild, typeof(OpenXmlCompositeElement));
                await RemoveAllTypedChildrenOnFile(testfile, GetLastSheetPart, GetAnyWithLeafChild, typeof(OpenXmlLeafElement));
            }
        }

        #endregion RemoveAllChildren

        #region RemoveChild

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task RemoveChildTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveChildOnFile(testfile, GetMainPart, GetElementWithChildren, GetAnyChild);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task RemoveChildPPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveChildOnFile(testfile, GetSlidePart, GetSlideTextBody, GetFirstChild);
                await RemoveChildOnFile(testfile, GetSlidePart, GetSlideTextBody, GetAnyChild);
                await RemoveChildOnFile(testfile, GetSlidePart, GetSlideTextBody, GetLastChild);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task RemoveChildXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveChildOnFile(testfile, GetLastSheetPart, GetSheetData, GetAnyChild);
            }
        }

        #endregion RemoveChild

        #region Remove

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task RemoveTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveOnFile(testfile, GetMainPart, GetAnyLeaf);
                await RemoveOnFile(testfile, GetMainPart, GetAnyComposite);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task RemovePPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveOnFile(testfile, GetSlidePart, GetSlideTextBody);
                await RemoveOnFile(testfile, GetSlidePart, GetAnyLeaf);
                await RemoveOnFile(testfile, GetSlidePart, GetAnyComposite);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task RemoveXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveOnFile(testfile, GetLastSheetPart, GetSheetData);
                await RemoveOnFile(testfile, GetLastSheetPart, GetAnyLeaf);
                await RemoveOnFile(testfile, GetLastSheetPart, GetAnyComposite);
            }
        }

        #endregion Remove

        #region ReplaceChild<T>(OpenXmlElement, T)

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task ReplaceChildTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await ReplaceChildOnFile(testfile, GetMainPart, GetBody, GetAnyChild, source, GetMainPart, GetAnyChild, typeof(OpenXmlElement));
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task ReplaceChildPPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await ReplaceChildOnFile(testfile, GetSlidePart, GetSlideTextBody, GetAnyChild, source, GetSlidePart, GetAnyChild, typeof(OpenXmlElement));
                await ReplaceChildOnFile(testfile, GetSlidePart, GetAnyWithLeafAndCompositeChild, GetAnyCompositeChild, source, GetSlidePart, GetAnyChild, typeof(OpenXmlCompositeElement));
                await ReplaceChildOnFile(testfile, GetSlidePart, GetAnyWithLeafAndCompositeChild, GetAnyLeafChild, source, GetSlidePart, GetAnyChild, typeof(OpenXmlLeafElement));
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task ReplaceChildXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await ReplaceChildOnFile(testfile, GetLastSheetPart, GetSheetData, GetAnyChild, source, GetLastSheetPart, GetAnyChild, typeof(OpenXmlElement));
            }
        }

        #endregion ReplaceChild<T>(OpenXmlElement, T)

        #region OpenXmlAttribute

        // w:rsidR="00B327F7" w:rsidRPr="00B327F7" w:rsidRDefault="00BB7AFC" w:rsidP="00EC35BB"
        // xmlns:ve="http://schemas.openxmlformats.org/markup-compatibility/2006"
        // xmlns:objA="urn:schemas-microsoft-com:office:office"
        // xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        // xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
        // xmlns:v="urn:schemas-microsoft-com:vml"
        // xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        // xmlns:w10="urn:schemas-microsoft-com:office:word"
        // xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        // xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"

        // xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        // xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
        [Test]
        public async Task OpenXmlAttributeValueTypeTest()
        {
            Console.WriteLine("Constructing a default OpenXmlAttribute and assign it to another variable...");
            var oxaX = default(OpenXmlAttribute);
            var oxaY = oxaX;
            await Assert.That(oxaY).IsEqualTo(oxaX);

            Console.WriteLine("Constructing OpenXmlAttribute w:rsidR and assigning it to another variable...");
            var wrsidR = new OpenXmlAttribute("w", "rsidR", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "00B327F7");
            var wrsidP = new OpenXmlAttribute("w", "rsidP", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "00EC35BB");

            await Assert.That(wrsidR).IsNotEqualTo(wrsidP);
        }

        [Test]
        public async Task OpenXmlAttributeEqualTest()
        {
            Console.WriteLine("Comparing two default OpenXmlAttribute...");
            var defaultA = default(OpenXmlAttribute);
            var defaultB = default(OpenXmlAttribute);
            await Assert.That(defaultB).IsEqualTo(defaultA);

            var wrsidRA = new OpenXmlAttribute("w", "rsidR", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "00B327F7");
            var wrsidRB = new OpenXmlAttribute("w", "rsidR", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "00B327F7");
            Console.WriteLine("Comparing two {0} OpenXmlAttribute with value {1}...", wrsidRA.GetFullName(), wrsidRA.Value);
            Console.WriteLine("HashCode for {0}: {1}", wrsidRA.XmlQualifiedName, wrsidRA.GetHashCode());
            await Assert.That(wrsidRB).IsEqualTo(wrsidRA);
            await Assert.That(wrsidRA.Equals((object)wrsidRB)).IsTrue().Because("Two OpenXmlAttribute with same leftBorders are NOT equal by Equals().");

            var wrsidR = new OpenXmlAttribute("w", "rsidR", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "00B327F7");
            var wrsidP = new OpenXmlAttribute("w", "rsidP", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "00EC35BB");
            Console.WriteLine("HashCode for {0}: {1}", wrsidR.XmlQualifiedName, wrsidR.GetHashCode());
            Console.WriteLine("HashCode for {0}: {1}", wrsidP.XmlQualifiedName, wrsidP.GetHashCode());
            Console.WriteLine("Comparing two different OpenXmlAttribute with different value...");
            await Assert.That(wrsidP).IsNotEqualTo(wrsidR);
            await Assert.That(wrsidR.Equals((object)wrsidP)).IsFalse().Because("Two different OpenXmlAttribute with different value are equal by Equals().");
        }

        #endregion OpenXmlAttribute

        #region GetAttribute(string localName, string namespaceUri)

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task DummyIEnumerableForExtendedAttributesTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            using (var package = testfile.Open(false))
            {
                var part = package.DescendantParts().Where(p => p.IsReflectable()).FirstOrDefault();
                var dom = part.RootElement;
                var e1 = dom.Descendants().Where(d => !d.ExtendedAttributes.Any()).PickSecond();

                await Assert.That(e1.ExtendedAttributes).IsNotNull();

                var e2 = dom.Descendants().Where(d => !d.ExtendedAttributes.Any()).PickFirst(d => d != e1);

                await Assert.That(e2.ExtendedAttributes).IsNotNull();
                await Assert.That(e2.ExtendedAttributes).IsEquivalentTo(e1.ExtendedAttributes, CollectionOrdering.Matching);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task GetAttributeTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await GetAttributeOnFile(testfile, GetMainPart, GetElementWithAttributes);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task GetAttributePPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await GetAttributeOnFile(testfile, GetSlidePart, GetElementWithAttributes);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task GetAttributeXSLTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await GetAttributeOnFile(testfile, GetLastSheetPart, GetElementWithAttributes);
            }
        }

        #endregion GetAttribute

        #region GetAttributes

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task GetAttributesTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await GetAttributesOnFile(testfile, GetMainPart, GetElementWithoutAttributes);
                await GetAttributesOnFile(testfile, GetMainPart, GetElementWithAttributes);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task GetAttributesPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await GetAttributesOnFile(testfile, GetSlidePart, GetElementWithoutAttributes);
                await GetAttributesOnFile(testfile, GetSlidePart, GetElementWithFixedAttributeOnly);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task GetAttributesXSLTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await GetAttributesOnFile(testfile, GetLastSheetPart, GetElementWithoutAttributes);
                await GetAttributesOnFile(testfile, GetLastSheetPart, GetElementWithFixedAttributeOnly);
            }
        }

        #endregion GetAttributes

        #region SetAttribute(OpenXmlAttribute)

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task SetAttributeTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await SetAttributeOnFile(testfile, GetMainPart, GetTextParagraph, source, GetMainPart, GetElementWithFixedAttributeOnly, GetExistingAttribute);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task SetAttributePPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await SetAttributeOnFile(testfile, GetSlidePart, GetSlideTextParagraph, source, GetSlidePart, GetElementWithFixedAttributeOnly, GetExistingAttribute);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task SetAttributeXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await SetAttributeOnFile(testfile, GetLastSheetPart, GetSheetData, source, GetLastSheetPart, GetElementWithFixedAttributeOnly, GetExistingAttribute);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task SetAttributesTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await SetAttributesOnFile(testfile, GetMainPart, GetAnyElement, source, GetMainPart, GetElementWithoutAttributes);
                await SetAttributesOnFile(testfile, GetMainPart, GetAnyElement, source, GetMainPart, GetElementWithAttributes);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task SetAttributesPPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await SetAttributesOnFile(testfile, GetSlidePart, GetAnyComposite, source, GetSlidePart, GetElementWithoutAttributes);
                await SetAttributesOnFile(testfile, GetSlidePart, GetAnyComposite, source, GetSlidePart, GetElementWithFixedAttributeOnly);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task SetAttributesXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await SetAttributesOnFile(testfile, GetLastSheetPart, GetAnyComposite, source, GetLastSheetPart, GetElementWithoutAttributes);
                await SetAttributesOnFile(testfile, GetLastSheetPart, GetAnyComposite, source, GetLastSheetPart, GetElementWithFixedAttributeOnly);
            }
        }

        #endregion SetAttribute(OpenXmlAttribute)

        #region RemoveAttribute(localName, namespaceUri)

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task RemoveAttributeTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveAttributeOnFile(testfile, GetMainPart, GetElementWithoutAttributes, GetFixedAttribute);
                await RemoveAttributeOnFile(testfile, GetMainPart, GetElementWithAttributes, GetExistingAttribute);
                await RemoveAttributeOnFile(testfile, GetMainPart, GetElementWithMixedAttribute, GetExistingFixedAttribute);
                await RemoveAttributeOnFile(testfile, GetMainPart, GetElementWithMixedAttribute, GetNonExistingFixedAttribute);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task RemoveAttributePPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveAttributeOnFile(testfile, GetSlidePart, GetElementWithFixedAttributeOnly, GetExistingFixedAttribute);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task RemoveAttributeXSLTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveAttributeOnFile(testfile, GetLastSheetPart, GetElementWithFixedAttributeOnly, GetExistingFixedAttribute);
            }
        }

        #endregion RemoveAttribute(localName, namespaceUri)

        #region ClearAllAttributes

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task ClearAllAttributesTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await ClearAllAttributesOnFile(testfile, GetMainPart, GetElementWithoutAttributes);
                await ClearAllAttributesOnFile(testfile, GetMainPart, GetElementWithAttributes);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task ClearAllAttributesPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await ClearAllAttributesOnFile(testfile, GetSlidePart, GetElementWithoutAttributes);
                await ClearAllAttributesOnFile(testfile, GetSlidePart, GetElementWithFixedAttributeOnly);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task ClearAllAttributesXSLTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await ClearAllAttributesOnFile(testfile, GetLastSheetPart, GetElementWithoutAttributes);
                await ClearAllAttributesOnFile(testfile, GetLastSheetPart, GetElementWithFixedAttributeOnly);
            }
        }

        #endregion ClearAllAttributes

        #region AddNamespaceDeclaration

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task AddNamespaceDeclarationTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await AddNamespaceDeclarationOnFile(testfile, GetMainPart, GetElementWithNamespaceDeclarations, source, GetAnyOpenXmlPart, GetElementWithNamespaceDeclarations, GetExistingNamespaceDeclaration);
                await AddNamespaceDeclarationOnFile(testfile, GetMainPart, GetElementWithoutNamespaceDeclarations, source, GetAnyOpenXmlPart, GetElementWithNamespaceDeclarations, GetExistingNamespaceDeclaration);
            }
        }
        #endregion AddNamespaceDeclaration

        #region NamespaceDeclarations

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task NamespaceDeclarationsTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await NamespaceDeclarationsOnFile(testfile, GetAnyOpenXmlPart, GetElementWithNamespaceDeclarations);
                await NamespaceDeclarationsOnFile(testfile, GetAnyOpenXmlPart, GetElementWithoutNamespaceDeclarations);
            }
        }
        #endregion NamespaceDeclarations

        #region RemoveNamespaceDeclaration
        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task RemoveNamespaceDeclarationTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await RemoveNamespaceDeclarationOnFile(testfile, GetAnyOpenXmlPart, GetElementWithNamespaceDeclarations, GetExistingNamespaceDeclaration);
                await RemoveNamespaceDeclarationOnFile(testfile, GetAnyOpenXmlPart, GetElementWithNamespaceDeclarations, GetNonExistingNamespaceDeclaration);
                await RemoveNamespaceDeclarationOnFile(testfile, GetAnyOpenXmlPart, GetElementWithoutNamespaceDeclarations, GetNonExistingNamespaceDeclaration);
            }
        }
        #endregion RemoveNamespaceDeclaration

        #region OuterXml

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task GetOuterXmlTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await GetOuterXmlOnFile(testfile, GetMainPart, GetElementWithoutAttributes);
                await GetOuterXmlOnFile(testfile, GetMainPart, GetElementWithoutChildren);
                await GetOuterXmlOnFile(testfile, GetMainPart, GetElementWithChildren);
                await GetOuterXmlOnFile(testfile, GetMainPart, GetElementWithAttributesAndChildren);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task GetOuterXmlPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await GetOuterXmlOnFile(testfile, GetSlidePart, GetElementWithoutAttributes);
                await GetOuterXmlOnFile(testfile, GetSlidePart, GetElementWithoutChildren);
                await GetOuterXmlOnFile(testfile, GetSlidePart, GetElementWithChildren);
                await GetOuterXmlOnFile(testfile, GetSlidePart, GetElementWithAttributesAndChildren);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task GetOuterXmlXSLTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await GetOuterXmlOnFile(testfile, GetLastSheetPart, GetElementWithoutAttributes);
                await GetOuterXmlOnFile(testfile, GetLastSheetPart, GetElementWithoutChildren);
                await GetOuterXmlOnFile(testfile, GetLastSheetPart, GetElementWithChildren);
                await GetOuterXmlOnFile(testfile, GetLastSheetPart, GetElementWithAttributesAndChildren);
            }
        }

        #endregion OuterXml

        #region Clone

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task CloneTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await CloneOnFile(testfile, GetMainPart, GetElementWithoutChildren);
                await CloneOnFile(testfile, GetMainPart, GetElementWithoutAttributes);
                await CloneOnFile(testfile, GetMainPart, GetElementWithChildren);
                await CloneOnFile(testfile, GetMainPart, GetElementWithAttributesAndChildren);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task ClonePPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await CloneOnFile(testfile, GetSlidePart, GetElementWithoutChildren);
                await CloneOnFile(testfile, GetSlidePart, GetElementWithoutAttributes);
                await CloneOnFile(testfile, GetSlidePart, GetElementWithChildren);
                await CloneOnFile(testfile, GetSlidePart, GetElementWithAttributesAndChildren);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task CloneXSLTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await CloneOnFile(testfile, GetLastSheetPart, GetElementWithoutChildren);
                await CloneOnFile(testfile, GetLastSheetPart, GetElementWithoutAttributes);
                await CloneOnFile(testfile, GetLastSheetPart, GetElementWithChildren);
                await CloneOnFile(testfile, GetLastSheetPart, GetElementWithAttributesAndChildren);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.Empty)]
        public async Task CloneNodeFalseTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await CloneNodeFalseOnFile(testfile, GetMainPart, GetElementWithoutAttributes);
                await CloneNodeFalseOnFile(testfile, GetMainPart, GetElementWithAttributesOnly);
                await CloneNodeFalseOnFile(testfile, GetMainPart, GetElementWithoutChildren);
                await CloneNodeFalseOnFile(testfile, GetMainPart, GetElementWithAttributesAndChildren);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task CloneNodeFalsePPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await CloneNodeFalseOnFile(testfile, GetSlidePart, GetElementWithoutAttributes);
                await CloneNodeFalseOnFile(testfile, GetSlidePart, GetElementWithAttributesOnly);
                await CloneNodeFalseOnFile(testfile, GetSlidePart, GetElementWithoutChildren);
                await CloneNodeFalseOnFile(testfile, GetSlidePart, GetElementWithAttributesAndChildren);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task CloneNodeFalseXSLTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await CloneNodeFalseOnFile(testfile, GetLastSheetPart, GetElementWithoutAttributes);
                await CloneNodeFalseOnFile(testfile, GetLastSheetPart, GetElementWithAttributesOnly);
                await CloneNodeFalseOnFile(testfile, GetLastSheetPart, GetElementWithoutChildren);
                await CloneNodeFalseOnFile(testfile, GetLastSheetPart, GetElementWithAttributesAndChildren);
            }
        }

        #endregion Clone

        #region InnerXml

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task GetInnerXmlTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await GetInnerXmlOnFile(testfile, GetMainPart, GetAnyLeaf);
                await GetInnerXmlOnFile(testfile, GetMainPart, GetAnyComposite);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task GetInnerXmlPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await GetInnerXmlOnFile(testfile, GetSlidePart, GetAnyLeaf);
                await GetInnerXmlOnFile(testfile, GetSlidePart, GetAnyComposite);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task GetInnerXmlXSLTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await GetInnerXmlOnFile(testfile, GetLastSheetPart, GetAnyLeaf);
                await GetInnerXmlOnFile(testfile, GetLastSheetPart, GetAnyComposite);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task SetInnerXmlPPTTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await SetInnerXmlOnFile(testfile, GetSlidePart, GetElementWithoutChildren, source, GetSlidePart, GetElementWithAttributesOnly);
                await SetInnerXmlOnFile(testfile, GetSlidePart, GetElementWithoutChildren, source, GetSlidePart, GetElementWithChildren);
                await SetInnerXmlOnFile(testfile, GetSlidePart, GetElementWithChildren, source, GetSlidePart, GetElementWithAttributesAndChildren);
                await SetInnerXmlOnFile(testfile, GetSlidePart, GetElementWithAttributesAndChildren, source, GetSlidePart, GetElementWithAttributesAndChildren);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task SetInnerXmlXSLTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook, false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await SetInnerXmlOnFile(testfile, GetLastSheetPart, GetElementWithoutChildren, source, GetLastSheetPart, GetElementWithAttributesOnly);
                await SetInnerXmlOnFile(testfile, GetLastSheetPart, GetElementWithoutChildren, source, GetLastSheetPart, GetElementWithChildren);
                await SetInnerXmlOnFile(testfile, GetLastSheetPart, GetElementWithChildren, source, GetLastSheetPart, GetElementWithAttributesAndChildren);
                await SetInnerXmlOnFile(testfile, GetLastSheetPart, GetElementWithAttributesAndChildren, source, GetLastSheetPart, GetElementWithAttributesAndChildren);
            }
        }

        #endregion InnerXml

        #region WriteTo

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task WriteToTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await WriteToOnFile(testfile, GetMainPart, GetElementWithoutAttributes);
                await WriteToOnFile(testfile, GetMainPart, GetElementWithoutChildren);
                await WriteToOnFile(testfile, GetMainPart, GetElementWithChildren);
                await WriteToOnFile(testfile, GetMainPart, GetElementWithAttributesAndChildren);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetPowerPointDocuments))]
        public async Task WriteToPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await WriteToOnFile(testfile, GetSlidePart, GetSlideTextBody);
                await WriteToOnFile(testfile, GetSlidePart, GetElementWithoutChildren);
                await WriteToOnFile(testfile, GetSlidePart, GetElementWithChildren);
                await WriteToOnFile(testfile, GetSlidePart, GetElementWithAttributesAndChildren);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetSpreadsheetDocuments))]
        public async Task WriteToXSLTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                await WriteToOnFile(testfile, GetLastSheetPart, GetSheetData);
                await WriteToOnFile(testfile, GetLastSheetPart, GetElementWithoutChildren);
                await WriteToOnFile(testfile, GetLastSheetPart, GetElementWithChildren);
                await WriteToOnFile(testfile, GetLastSheetPart, GetElementWithAttributesAndChildren);
            }
        }

        #endregion WriteTo

        #region Events

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventAppendChildTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getBody4Event = e => GetBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getBodyNoEvent = e => GetBody(e).SetEventHandler(InvalidEventHandler);

                await PendTestOnFile(testfile, GetMainPart, getBody4Event, source, GetMainPart, getBodyNoEvent, PendType.Append);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventPreppendChildTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getBody4Event = e => GetBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getBodyNoEvent = e => GetBody(e).SetEventHandler(InvalidEventHandler);

                await PendTestOnFile(testfile, GetMainPart, getBody4Event, source, GetMainPart, getBodyNoEvent, PendType.Prepend);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventAppendArrayTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getBody4Event = e => GetBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getBodyNoEvent = e => GetBody(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getTextParagraphNoEvent = e => GetTextParagraph(e).SetEventHandler(InvalidEventHandler);

                await AppendCollectionOnFile(testfile, GetMainPart, getBody4Event, source, GetMainPart, getTextParagraphNoEvent, AppendCollectionType.Array);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventAppendIEnumerableTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getBody4Event = e => GetBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);

                await AppendCollectionOnFile(testfile, GetMainPart, getBody4Event, source, GetMainPart, getAnyCompositeNoEvent, AppendCollectionType.IEnumerable);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventInsertBeforeTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getBody4Event = e => GetBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getTextParagraphNoEvent = e => GetTextParagraph(e).SetEventHandler(InvalidEventHandler);

                await InsertTestOnFile(testfile, GetMainPart, getBody4Event, source, GetMainPart, getTextParagraphNoEvent, GetFirstChild, InsertType.Before);
                await InsertTestOnFile(testfile, GetMainPart, getBody4Event, source, GetMainPart, getTextParagraphNoEvent, GetLastChild, InsertType.Before);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventInsertAfterTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getBody4Event = e => GetBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getTextParagraphNoEvent = e => GetTextParagraph(e).SetEventHandler(InvalidEventHandler);

                await InsertTestOnFile(testfile, GetMainPart, getBody4Event, source, GetMainPart, getTextParagraphNoEvent, GetLastChild, InsertType.After);
                await InsertTestOnFile(testfile, GetMainPart, getBody4Event, source, GetMainPart, getTextParagraphNoEvent, GetFirstChild, InsertType.After);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventInsertAtTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getBody4Event = e => GetBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getTextParagraphNoEvent = e => GetTextParagraph(e).SetEventHandler(InvalidEventHandler);

                await InsertAtOnFile(testfile, GetMainPart, getBody4Event, source, GetMainPart, getTextParagraphNoEvent, InsertAtPosition.AnyValid);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventInsertRelativeTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getBody4Event = e => GetBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getTextParagraphNoEvent = e => GetTextParagraph(e).SetEventHandler(InvalidEventHandler);

                await InsertRelativeOnFile(testfile, GetMainPart, getBody4Event, source, GetMainPart, getTextParagraphNoEvent, InsertRel.AfterSelf);
                await InsertRelativeOnFile(testfile, GetMainPart, getBody4Event, source, GetMainPart, getTextParagraphNoEvent, InsertRel.BeforeSelf);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventRemoveAllChildrenTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getBody4Event = e => GetBody(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getElementWithoutChildren4Event = e => GetElementWithoutChildren(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getElementWithChildren4Event = e => GetElementWithChildren(e).SetEventHandler(ValidRemoveEventHandler);

                await RemoveAllChildrenOnFile(testfile, GetMainPart, getElementWithChildren4Event);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventRemoveAllTypedChildrenTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyWithLeafAndCompositeElement4Event = e => GetAnyWithLeafAndCompositeChild(e).SetEventHandler(ValidRemoveEventHandler);

                await RemoveAllTypedChildrenOnFile(testfile, GetMainPart, getAnyWithLeafAndCompositeElement4Event, typeof(OpenXmlCompositeElement));
                await RemoveAllTypedChildrenOnFile(testfile, GetMainPart, getAnyWithLeafAndCompositeElement4Event, typeof(OpenXmlLeafElement));
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventRemoveChildTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getBody4Event = e => GetBody(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getAnyChild4Event = e => GetAnyChild(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getAnyLeaf4Event = e => GetAnyLeaf(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getAnyComposite4Event = e => GetAnyComposite(e).SetEventHandler(ValidRemoveEventHandler);

                await RemoveChildOnFile(testfile, GetMainPart, getBody4Event, GetAnyChild);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventRemoveTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getBody4Event = e => GetBody(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getAnyChild4Event = e => GetAnyChild(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getAnyLeaf4Event = e => GetAnyLeaf(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getAnyComposite4Event = e => GetAnyComposite(e).SetEventHandler(ValidRemoveEventHandler);

                await RemoveOnFile(testfile, GetAnyOpenXmlPart, getAnyChild4Event);
                await RemoveOnFile(testfile, GetAnyOpenXmlPart, getAnyLeaf4Event);
                await RemoveOnFile(testfile, GetAnyOpenXmlPart, getAnyComposite4Event);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventReplaceChildTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getBody4Event = e => GetBody(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getAnyChild4Event = e => GetAnyChild(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getAnyLeafChild4Event = e => GetAnyLeafChild(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getAnyCompositeChild4Event = e => GetAnyCompositeChild(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getAnyWithLeafAndCompositeElement4Event = e => GetAnyWithLeafAndCompositeChild(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getBodyNoEvent = e => GetBody(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getAnyChildNoEvent = e => GetAnyChild(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getAnyLeafChildNoEvent = e => GetAnyLeafChild(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getAnyCompositeChildNoEvent = e => GetAnyCompositeChild(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getAnyWithLeafAndCompositeElementNoEvent = e => GetAnyWithLeafAndCompositeChild(e).SetEventHandler(InvalidEventHandler);

                await ReplaceChildOnFile(testfile, GetMainPart, GetBody, getAnyChild4Event, source, GetMainPart, getAnyChildNoEvent, typeof(OpenXmlElement));
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventGetAttributeTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getElementWithAttributesNoEvent = e => GetElementWithAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);

                await GetAttributeOnFile(testfile, GetMainPart, getElementWithAttributesNoEvent);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task EventGetAttributesTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesNoEvent = e => GetElementWithAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithFixedAttributeOnlyNoEvent = e => GetElementWithFixedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithExtendedAttributeOnlyNoEvent = e => GetElementWithExtendedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithMixedAttributeNoEvent = e => GetElementWithMixedAttribute(e).SetEventHandler(InvalidEventHandler);

                await GetAttributesOnFile(testfile, GetMainPart, getElementWithoutAttributesNoEvent);
                await GetAttributesOnFile(testfile, GetMainPart, getElementWithAttributesNoEvent);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task EventSetAttributeTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesNoEvent = e => GetElementWithAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithFixedAttributeOnlyNoEvent = e => GetElementWithFixedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithExtendedAttributeOnlyNoEvent = e => GetElementWithExtendedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithMixedAttributeNoEvent = e => GetElementWithMixedAttribute(e).SetEventHandler(InvalidEventHandler);

                await SetAttributeOnFile(testfile, GetMainPart, getAnyCompositeNoEvent, source, GetMainPart, getElementWithAttributesNoEvent, GetExistingAttribute);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task EventSetAttributesTest(string testPath)
        {
            using (var source = TestAssets.OpenFile(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithFixedAttributeOnlyNoEvent = e => GetElementWithFixedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithExtendedAttributeOnlyNoEvent = e => GetElementWithExtendedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithMixedAttributeNoEvent = e => GetElementWithMixedAttribute(e).SetEventHandler(InvalidEventHandler);

                await SetAttributesOnFile(testfile, GetMainPart, getAnyCompositeNoEvent, source, GetMainPart, getElementWithoutAttributesNoEvent);
                await SetAttributesOnFile(testfile, GetMainPart, getAnyCompositeNoEvent, source, GetMainPart, getElementWithFixedAttributeOnlyNoEvent);
                await SetAttributesOnFile(testfile, GetMainPart, getAnyCompositeNoEvent, source, GetMainPart, getElementWithMixedAttributeNoEvent);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task EventRemoveAttributeTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesNoEvent = e => GetElementWithAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithFixedAttributeOnlyNoEvent = e => GetElementWithFixedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithExtendedAttributeOnlyNoEvent = e => GetElementWithExtendedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithMixedAttributeNoEvent = e => GetElementWithMixedAttribute(e).SetEventHandler(InvalidEventHandler);

                await RemoveAttributeOnFile(testfile, GetAnyOpenXmlPart, getElementWithAttributesNoEvent, GetExistingAttribute);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task EventClearAllAttributesTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithFixedAttributeOnlyNoEvent = e => GetElementWithFixedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithExtendedAttributeOnlyNoEvent = e => GetElementWithExtendedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithMixedAttributeNoEvent = e => GetElementWithMixedAttribute(e).SetEventHandler(InvalidEventHandler);

                await ClearAllAttributesOnFile(testfile, GetMainPart, getElementWithoutAttributesNoEvent);
                await ClearAllAttributesOnFile(testfile, GetMainPart, getElementWithFixedAttributeOnlyNoEvent);
                await ClearAllAttributesOnFile(testfile, GetMainPart, getElementWithExtendedAttributeOnlyNoEvent);
                await ClearAllAttributesOnFile(testfile, GetMainPart, getElementWithMixedAttributeNoEvent);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task EventGetOuterXmlTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutChildrenNoEvent = e => GetElementWithoutChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithChildrenNoEvent = e => GetElementWithChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesAndChildrenNoEvent = e => GetElementWithAttributesAndChildren(e).SetEventHandler(InvalidEventHandler);

                await GetOuterXmlOnFile(testfile, GetMainPart, getElementWithoutAttributesNoEvent);
                await GetOuterXmlOnFile(testfile, GetMainPart, getElementWithoutChildrenNoEvent);
                await GetOuterXmlOnFile(testfile, GetMainPart, getElementWithChildrenNoEvent);
                await GetOuterXmlOnFile(testfile, GetMainPart, getElementWithAttributesAndChildrenNoEvent);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task EventCloneTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutChildrenNoEvent = e => GetElementWithoutChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithChildrenNoEvent = e => GetElementWithChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesAndChildrenNoEvent = e => GetElementWithAttributesAndChildren(e).SetEventHandler(InvalidEventHandler);

                await CloneOnFile(testfile, GetMainPart, getElementWithoutChildrenNoEvent);
                await CloneOnFile(testfile, GetMainPart, getElementWithoutAttributesNoEvent);
                await CloneOnFile(testfile, GetMainPart, getElementWithChildrenNoEvent);
                await CloneOnFile(testfile, GetMainPart, getElementWithAttributesAndChildrenNoEvent);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task EventCloneNodeFalseTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutChildrenNoEvent = e => GetElementWithoutChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesOnlyNoEvent = e => GetElementWithAttributesOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesAndChildrenNoEvent = e => GetElementWithAttributesAndChildren(e).SetEventHandler(InvalidEventHandler);

                await CloneNodeFalseOnFile(testfile, GetMainPart, getElementWithoutAttributesNoEvent);
                await CloneNodeFalseOnFile(testfile, GetMainPart, getElementWithAttributesOnlyNoEvent);
                await CloneNodeFalseOnFile(testfile, GetMainPart, getElementWithoutChildrenNoEvent);
                await CloneNodeFalseOnFile(testfile, GetMainPart, getElementWithAttributesAndChildrenNoEvent);
            }
        }

        [Test]
        [MethodDataSource(nameof(GetWordprocessingDocuments))]
        public async Task EventGetInnerXmlTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyLeafNoEvent = e => GetAnyLeaf(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutChildrenNoEvent = e => GetElementWithoutChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesOnlyNoEvent = e => GetElementWithAttributesOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesAndChildrenNoEvent = e => GetElementWithAttributesAndChildren(e).SetEventHandler(InvalidEventHandler);

                await GetInnerXmlOnFile(testfile, GetMainPart, getAnyLeafNoEvent);
                await GetInnerXmlOnFile(testfile, GetMainPart, getAnyCompositeNoEvent);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventSetInnerXmlTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getElementWithoutChildren4Event = e => GetElementWithoutChildren(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getElementWithChildren4Event = e => GetElementWithChildren(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getElementWithAttributesAndChildren4Event = e => GetElementWithAttributesAndChildren(e).SetEventHandler(ValidReplaceEventHandler);

                GetTargetElement getElementWithAttributesOnlyNoEvent = e => GetElementWithAttributesOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithChildrenNoEvent = e => GetElementWithChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesAndChildrenNoEvent = e => GetElementWithAttributesAndChildren(e).SetEventHandler(InvalidEventHandler);

                await SetInnerXmlOnFile(testfile, GetMainPart, getElementWithAttributesAndChildren4Event, source, GetMainPart, getElementWithAttributesAndChildrenNoEvent);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        public async Task EventWriteToTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getBodyNoEvent = e => GetBody(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutChildrenNoEvent = e => GetElementWithoutChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithChildrenNoEvent = e => GetElementWithChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesAndChildrenNoEvent = e => GetElementWithAttributesAndChildren(e).SetEventHandler(InvalidEventHandler);

                await WriteToOnFile(testfile, GetMainPart, getElementWithoutChildrenNoEvent);
                await WriteToOnFile(testfile, GetMainPart, getElementWithChildrenNoEvent);
                await WriteToOnFile(testfile, GetMainPart, getElementWithAttributesAndChildrenNoEvent);
            }
        }

        #endregion Events

        #region PPT Events

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx, TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventAppendChildPPTTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getSlideTextBody4Event = e => GetSlideTextBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getSlideTextBodyNoEvent = e => GetSlideTextBody(e).SetEventHandler(InvalidEventHandler);

                await PendTestOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextBodyNoEvent, PendType.Append);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx, TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventPreppendChildPPTTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getSlideTextBody4Event = e => GetSlideTextBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getSlideTextBodyNoEvent = e => GetSlideTextBody(e).SetEventHandler(InvalidEventHandler);

                await PendTestOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextBodyNoEvent, PendType.Prepend);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx, TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventAppendArrayPPTTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getSlideTextBody4Event = e => GetSlideTextBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getSlideTextBodyNoEvent = e => GetSlideTextBody(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getSlideTextParagraphNoEvent = e => GetSlideTextParagraph(e).SetEventHandler(InvalidEventHandler);

                await AppendCollectionOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextParagraphNoEvent, AppendCollectionType.Array);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx, TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventAppendIEnumerablePPTTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getSlideTextBody4Event = e => GetSlideTextBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);

                await AppendCollectionOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getAnyCompositeNoEvent, AppendCollectionType.IEnumerable);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx, TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventInsertBeforePPTTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getSlideTextBody4Event = e => GetSlideTextBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getSlideTextParagraphNoEvent = e => GetSlideTextParagraph(e).SetEventHandler(InvalidEventHandler);

                await InsertTestOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextParagraphNoEvent, GetFirstChild, InsertType.Before);
                await InsertTestOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextParagraphNoEvent, GetLastChild, InsertType.Before);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx, TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventInsertAfterPPTTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getSlideTextBody4Event = e => GetSlideTextBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getSlideTextParagraphNoEvent = e => GetSlideTextParagraph(e).SetEventHandler(InvalidEventHandler);

                await InsertTestOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextParagraphNoEvent, GetLastChild, InsertType.After);
                await InsertTestOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextParagraphNoEvent, GetFirstChild, InsertType.After);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx, TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventInsertAtPPTTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getSlideTextBody4Event = e => GetSlideTextBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getSlideTextParagraphNoEvent = e => GetSlideTextParagraph(e).SetEventHandler(InvalidEventHandler);

                await InsertAtOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextParagraphNoEvent, InsertAtPosition.AnyValid);
                await InsertAtOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextParagraphNoEvent, InsertAtPosition.AsFirst);
                await InsertAtOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextParagraphNoEvent, InsertAtPosition.NextToFirst);
                await InsertAtOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextParagraphNoEvent, InsertAtPosition.NextToLast);
                await InsertAtOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextParagraphNoEvent, InsertAtPosition.AsLast);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx, TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventInertRelativePPTTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getSlideTextBody4Event = e => GetSlideTextBody(e).SetEventHandler(ValidInsertEventHandler);
                GetTargetElement getSlideTextParagraphNoEvent = e => GetSlideTextParagraph(e).SetEventHandler(InvalidEventHandler);

                await InsertRelativeOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextParagraphNoEvent, InsertRel.AfterSelf);
                await InsertRelativeOnFile(testfile, GetSlidePart, getSlideTextBody4Event, source, GetSlidePart, getSlideTextParagraphNoEvent, InsertRel.BeforeSelf);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventRemoveAllChildrenPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getSlideTextBody4Event = e => GetSlideTextBody(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getElementWithoutChildren4Event = e => GetElementWithoutChildren(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getElementWithChildren4Event = e => GetElementWithChildren(e).SetEventHandler(ValidRemoveEventHandler);

                await RemoveAllChildrenOnFile(testfile, GetSlidePart, getElementWithChildren4Event);
                await RemoveAllChildrenOnFile(testfile, GetSlidePart, getElementWithoutChildren4Event);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventRemoveAllTypedChildrenPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyWithLeafAndCompositeElement4Event = e => GetAnyWithLeafAndCompositeChild(e).SetEventHandler(ValidRemoveEventHandler);

                await RemoveAllTypedChildrenOnFile(testfile, GetSlidePart, getAnyWithLeafAndCompositeElement4Event, typeof(OpenXmlCompositeElement));
                await RemoveAllTypedChildrenOnFile(testfile, GetSlidePart, getAnyWithLeafAndCompositeElement4Event, typeof(OpenXmlLeafElement));
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventRemoveChildPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getSlideTextBody4Event = e => GetSlideTextBody(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getAnyChild4Event = e => GetAnyChild(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getAnyLeaf4Event = e => GetAnyLeaf(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getAnyComposite4Event = e => GetAnyComposite(e).SetEventHandler(ValidRemoveEventHandler);

                await RemoveChildOnFile(testfile, GetSlidePart, getSlideTextBody4Event, GetFirstChild);
                await RemoveChildOnFile(testfile, GetSlidePart, getSlideTextBody4Event, GetAnyChild);
                await RemoveChildOnFile(testfile, GetSlidePart, getSlideTextBody4Event, GetLastChild);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventRemovePPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getSlideTextBody4Event = e => GetSlideTextBody(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getAnyChild4Event = e => GetAnyChild(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getAnyLeaf4Event = e => GetAnyLeaf(e).SetEventHandler(ValidRemoveEventHandler);
                GetTargetElement getAnyComposite4Event = e => GetAnyComposite(e).SetEventHandler(ValidRemoveEventHandler);

                await RemoveOnFile(testfile, GetSlidePart, getSlideTextBody4Event);
                await RemoveOnFile(testfile, GetSlidePart, getAnyChild4Event);
                await RemoveOnFile(testfile, GetSlidePart, getAnyLeaf4Event);
                await RemoveOnFile(testfile, GetSlidePart, getAnyComposite4Event);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx, TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventReplaceChildPPTTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getSlideTextBody4Event = e => GetSlideTextBody(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getAnyChild4Event = e => GetAnyChild(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getAnyLeafChild4Event = e => GetAnyLeafChild(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getAnyCompositeChild4Event = e => GetAnyCompositeChild(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getAnyWithLeafAndCompositeElement4Event = e => GetAnyWithLeafAndCompositeChild(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getSlideTextBodyNoEvent = e => GetSlideTextBody(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getAnyChildNoEvent = e => GetAnyChild(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getAnyLeafChildNoEvent = e => GetAnyLeafChild(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getAnyCompositeChildNoEvent = e => GetAnyCompositeChild(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getAnyWithLeafAndCompositeElementNoEvent = e => GetAnyWithLeafAndCompositeChild(e).SetEventHandler(InvalidEventHandler);

                await ReplaceChildOnFile(testfile, GetSlidePart, GetSlideTextBody, getAnyChild4Event, source, GetSlidePart, getAnyChildNoEvent, typeof(OpenXmlElement));
                await ReplaceChildOnFile(testfile, GetSlidePart, GetAnyWithLeafAndCompositeChild, getAnyCompositeChild4Event, source, GetSlidePart, getAnyChildNoEvent, typeof(OpenXmlCompositeElement));
                await ReplaceChildOnFile(testfile, GetSlidePart, GetAnyWithLeafAndCompositeChild, getAnyLeafChild4Event, source, GetSlidePart, getAnyChildNoEvent, typeof(OpenXmlLeafElement));
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventGetAttributePPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getElementWithAttributesNoEvent = e => GetElementWithAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);

                await GetAttributeOnFile(testfile, GetSlidePart, getElementWithAttributesNoEvent);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventGetAttributesPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithFixedAttributeOnlyNoEvent = e => GetElementWithFixedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithExtendedAttributeOnlyNoEvent = e => GetElementWithExtendedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithMixedAttributeNoEvent = e => GetElementWithMixedAttribute(e).SetEventHandler(InvalidEventHandler);

                await GetAttributesOnFile(testfile, GetSlidePart, GetElementWithFixedAttributeOnly);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx, TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventSetAttributePPTTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesNoEvent = e => GetElementWithAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithFixedAttributeOnlyNoEvent = e => GetElementWithFixedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithExtendedAttributeOnlyNoEvent = e => GetElementWithExtendedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithMixedAttributeNoEvent = e => GetElementWithMixedAttribute(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getSlideTextParagraphNoEvent = e => GetSlideTextParagraph(e).SetEventHandler(InvalidEventHandler);

                await SetAttributeOnFile(testfile, GetSlidePart, getAnyCompositeNoEvent, source, GetSlidePart, getElementWithAttributesNoEvent, GetExistingAttribute);
                await SetAttributeOnFile(testfile, GetSlidePart, getSlideTextParagraphNoEvent, source, GetSlidePart, getElementWithFixedAttributeOnlyNoEvent, GetExistingAttribute);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx, TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventSetAttributesPPTTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithFixedAttributeOnlyNoEvent = e => GetElementWithFixedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithExtendedAttributeOnlyNoEvent = e => GetElementWithExtendedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithMixedAttributeNoEvent = e => GetElementWithMixedAttribute(e).SetEventHandler(InvalidEventHandler);

                await SetAttributesOnFile(testfile, GetSlidePart, getAnyCompositeNoEvent, source, GetMainPart, getElementWithoutAttributesNoEvent);
                await SetAttributesOnFile(testfile, GetSlidePart, getAnyCompositeNoEvent, source, GetMainPart, getElementWithFixedAttributeOnlyNoEvent);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventRemoveAttributePPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithFixedAttributeOnlyNoEvent = e => GetElementWithFixedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithExtendedAttributeOnlyNoEvent = e => GetElementWithExtendedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithMixedAttributeNoEvent = e => GetElementWithMixedAttribute(e).SetEventHandler(InvalidEventHandler);

                await RemoveAttributeOnFile(testfile, GetSlidePart, GetElementWithFixedAttributeOnly, GetExistingFixedAttribute);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventClearAllAttributesPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithFixedAttributeOnlyNoEvent = e => GetElementWithFixedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithExtendedAttributeOnlyNoEvent = e => GetElementWithExtendedAttributeOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithMixedAttributeNoEvent = e => GetElementWithMixedAttribute(e).SetEventHandler(InvalidEventHandler);

                await ClearAllAttributesOnFile(testfile, GetSlidePart, getElementWithoutAttributesNoEvent);
                await ClearAllAttributesOnFile(testfile, GetSlidePart, getElementWithFixedAttributeOnlyNoEvent);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventGetOuterXmlPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutChildrenNoEvent = e => GetElementWithoutChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithChildrenNoEvent = e => GetElementWithChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesAndChildrenNoEvent = e => GetElementWithAttributesAndChildren(e).SetEventHandler(InvalidEventHandler);

                await GetOuterXmlOnFile(testfile, GetSlidePart, getElementWithoutAttributesNoEvent);
                await GetOuterXmlOnFile(testfile, GetSlidePart, getElementWithoutChildrenNoEvent);
                await GetOuterXmlOnFile(testfile, GetSlidePart, getElementWithChildrenNoEvent);
                await GetOuterXmlOnFile(testfile, GetSlidePart, getElementWithAttributesAndChildrenNoEvent);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventClonePPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutChildrenNoEvent = e => GetElementWithoutChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithChildrenNoEvent = e => GetElementWithChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesAndChildrenNoEvent = e => GetElementWithAttributesAndChildren(e).SetEventHandler(InvalidEventHandler);

                await CloneOnFile(testfile, GetSlidePart, getElementWithoutChildrenNoEvent);
                await CloneOnFile(testfile, GetSlidePart, getElementWithoutAttributesNoEvent);
                await CloneOnFile(testfile, GetSlidePart, getElementWithChildrenNoEvent);
                await CloneOnFile(testfile, GetSlidePart, getElementWithAttributesAndChildrenNoEvent);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventCloneNodeFalsePPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutAttributesNoEvent = e => GetElementWithoutAttributes(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutChildrenNoEvent = e => GetElementWithoutChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesOnlyNoEvent = e => GetElementWithAttributesOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesAndChildrenNoEvent = e => GetElementWithAttributesAndChildren(e).SetEventHandler(InvalidEventHandler);

                await CloneNodeFalseOnFile(testfile, GetSlidePart, getElementWithoutAttributesNoEvent);
                await CloneNodeFalseOnFile(testfile, GetSlidePart, getElementWithAttributesOnlyNoEvent);
                await CloneNodeFalseOnFile(testfile, GetSlidePart, getElementWithoutChildrenNoEvent);
                await CloneNodeFalseOnFile(testfile, GetSlidePart, getElementWithAttributesAndChildrenNoEvent);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventGetInnerXmlPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getAnyLeafNoEvent = e => GetAnyLeaf(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getAnyCompositeNoEvent = e => GetAnyComposite(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutChildrenNoEvent = e => GetElementWithoutChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesOnlyNoEvent = e => GetElementWithAttributesOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesAndChildrenNoEvent = e => GetElementWithAttributesAndChildren(e).SetEventHandler(InvalidEventHandler);

                await GetInnerXmlOnFile(testfile, GetSlidePart, GetAnyLeaf);
                await GetInnerXmlOnFile(testfile, GetSlidePart, GetAnyComposite);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx, TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventSetInnerXmlPPTTest(string sourcePath, string testPath)
        {
            using (var source = TestAssets.OpenFile(sourcePath, true))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getElementWithoutChildren4Event = e => GetElementWithoutChildren(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getElementWithChildren4Event = e => GetElementWithChildren(e).SetEventHandler(ValidReplaceEventHandler);
                GetTargetElement getElementWithAttributesAndChildren4Event = e => GetElementWithAttributesAndChildren(e).SetEventHandler(ValidReplaceEventHandler);

                GetTargetElement getElementWithAttributesOnlyNoEvent = e => GetElementWithAttributesOnly(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithChildrenNoEvent = e => GetElementWithChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesAndChildrenNoEvent = e => GetElementWithAttributesAndChildren(e).SetEventHandler(InvalidEventHandler);

                await SetInnerXmlOnFile(testfile, GetSlidePart, getElementWithoutChildren4Event, source, GetSlidePart, getElementWithAttributesOnlyNoEvent);
                await SetInnerXmlOnFile(testfile, GetSlidePart, getElementWithoutChildren4Event, source, GetSlidePart, getElementWithChildrenNoEvent);
                await SetInnerXmlOnFile(testfile, GetSlidePart, getElementWithChildren4Event, source, GetSlidePart, getElementWithAttributesAndChildrenNoEvent);
                await SetInnerXmlOnFile(testfile, GetSlidePart, getElementWithAttributesAndChildren4Event, source, GetSlidePart, getElementWithAttributesAndChildrenNoEvent);
            }
        }

        [Test]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        public async Task EventWriteToPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            {
                GetTargetElement getSlideTextBodyNoEvent = e => GetSlideTextBody(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithoutChildrenNoEvent = e => GetElementWithoutChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithChildrenNoEvent = e => GetElementWithChildren(e).SetEventHandler(InvalidEventHandler);
                GetTargetElement getElementWithAttributesAndChildrenNoEvent = e => GetElementWithAttributesAndChildren(e).SetEventHandler(InvalidEventHandler);

                await WriteToOnFile(testfile, GetSlidePart, getSlideTextBodyNoEvent);
                await WriteToOnFile(testfile, GetSlidePart, getElementWithoutChildrenNoEvent);
                await WriteToOnFile(testfile, GetSlidePart, getElementWithChildrenNoEvent);
                await WriteToOnFile(testfile, GetSlidePart, getElementWithAttributesAndChildrenNoEvent);
            }
        }

        #endregion PPT Events

        #region Annotation

        // AddAnnotation
        // Annotation(Type)
        // Annotation<T>()
        // Annotations(Type)
        // Annotations<T>()
        // RemoveAnnotations(Type)
        // RemoveAnnotations<T>()
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        [Test]
        public async Task AnnotationTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            using (var target = testfile.Open(true))
            {
                Console.WriteLine("Loading target MainPart...");
                var hostPart = target.MainPart();

                if (!hostPart.IsReflectable())
                {
                    Console.WriteLine("Warning: Current hostPart is NOT reflectable.");
                }

                await AnnotationType(hostPart, GetBody);
                await AnnotationT(hostPart, GetBody);
                await AnnotationArray(hostPart, GetBody);
                await AnnotationCollection(hostPart, GetBody);
            }
        }

        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        [Test]
        public async Task AnnotationPPTTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            using (var target = testfile.Open(true))
            {
                Console.WriteLine("Loading target MainPart...");
                var hostPart = GetSlidePart(target);

                if (!hostPart.IsReflectable())
                {
                    Console.WriteLine("Warning: Current hostPart is NOT reflectable.");
                }

                await AnnotationType(hostPart, GetSlideTextBody);
                await AnnotationT(hostPart, GetSlideTextBody);
                await AnnotationArray(hostPart, GetSlideTextBody);
                await AnnotationCollection(hostPart, GetSlideTextBody);
            }
        }

        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.SharedWorkbook)]
        [Test]
        public async Task AnnotationXSLTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            using (var target = testfile.Open(true))
            {
                Console.WriteLine("Loading target MainPart...");
                var hostPart = GetLastSheetPart(target);

                if (!hostPart.IsReflectable())
                {
                    Console.WriteLine("Warning: Current hostPart is NOT reflectable.");
                }

                await AnnotationType(hostPart, GetSheetData);
                await AnnotationT(hostPart, GetSheetData);
                await AnnotationArray(hostPart, GetSheetData);
                await AnnotationCollection(hostPart, GetSheetData);
            }
        }

        #endregion Annotation

        #region InvalidOperations

        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd, TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR)]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Presentation.Smallset.Text_withExtrusion_200charsAnimationFlyInallatoncepptx, TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Spreadsheet.Smallset.SharedWorkbook, TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook)]
        [Test]
        public void AppendArrayWithElementsOnTree(string sourcePath, string testPath) => Assert.ThrowsExactly<InvalidOperationException>(() =>
                                                                                                  {
                                                                                                      using (var sourcefile = TestAssets.OpenFile(sourcePath, true))
                                                                                                      using (var sourcePackage = sourcefile.Open(true))
                                                                                                      using (var testfile = TestAssets.OpenFile(testPath, false))
                                                                                                      using (var testPackage = testfile.Open(false))
                                                                                                      {
                                                                                                          var root = sourcePackage.MainPart().RootElement();

                                                                                                          GetFirstChild(root).AppendChild(testPackage.MainPart().RootElement().Elements().FirstOrDefault());

                                                                                                          root.PartRootElement().Save();
                                                                                                      }
                                                                                                  });

        #endregion InvalidOperations

        #region Bug Regression

        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR, TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        [Test]
        public void Bug242463_SetRootXmlTest(string sourcePath, string testPath)
        {
            using (var sourcefile = TestAssets.OpenFile(sourcePath, false))
            using (var sourcePackage = sourcefile.Open(false))
            using (var testfile = TestAssets.OpenFile(testPath, true))
            using (var testpackage = testfile.Open(true))
            {
                var root = testpackage.MainPart().RootElement();
                var root2 = new Document(sourcePackage.MainPart().RootElement().OuterXml);
                root2.Save(testpackage.MainPart() as MainDocumentPart);
            }
        }

        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.Wordprocessing.Paragraph.AdjustRightInd)]
        [Test]
        public async Task Bug247894_LoadDocumentTest(string testPath)
        {
            using (var testfile = TestAssets.OpenFile(testPath, true))
            using (var testpackage = testfile.Open(true))
            {
                var root = testpackage.MainPart().RootElement();
                var document = await Assert.That(root).IsTypeOf<Document>();

                document.GetPartRootElement().Save();
            }
        }

        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.ForTestCase.Bug242602_SDT_unknown)]
        [Test]
        public async Task Bug242602_UnknownElement_Text(string path)
        {
            using (var testfile = TestAssets.OpenFile(path, false))
            using (var testpackage = testfile.Open(false))
            {
                var unknowns = testpackage.DescendantParts()
                    .Where(p => p.IsReflectable())
                    .SelectMany(p => p.RootElement().Descendants<OpenXmlUnknownElement>())
                    .ToList();

                await Assert.That(unknowns).IsNotEmpty();

                foreach (var unknown in unknowns)
                {
                    await Assert.That(unknown).IsNotNull();
                }
            }
        }

        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.ForTestCase.Bug201775_testfile)]
        [Test]
        public void Bug201775_lockedCanvas(string path)
        {
            using (var testfile = TestAssets.OpenFile(path, false))
            using (var package = testfile.Open(false))
            {
                var doc = (package as WordprocessingDocument).MainDocumentPart.Document;

                // DocumentFormat.OpenXml.Drawing.LockedCanvas
                var element = doc.Descendants().Where(e => e.LocalName == "lockedCanvas").FirstOrDefault();
                if (element is null)
                {
                    Console.WriteLine("Warning: No lockedCanvas element found in specified document.");
                    return;
                }

                if (element is OpenXmlUnknownElement)
                {
                    Assert.Fail(string.Format("Element {0} is loaded as OpenXmlUnknownElement, instead of expected LockedCanvasElement.", element.Path()));
                }
                else
                {
                    Console.WriteLine("Element {0} is loaded as strongly type {1}.", element.Path(), element.GetType().FullName);
                }
            }
        }

        [Test]

        // [Description("Office14: 687665")]
        public void Bug687665_NewElementFromOuterXmlWithACB()
        {
            try
            {
                Console.WriteLine("Constructing Paragraph with OuterXml...");
                var xml = "<w:p xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" mc:Ignorable=\"w14\" " +
                    "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:v=\"urn:schemas-microsoft-com:vml\" " +
                "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:rsidR=\"00A35C47\" w14:paraId=\"017B6C57\" w14:editId=\"32F17AD3\" >" +
                "<w:r><mc:AlternateContent>" +
                "<mc:Choice Requires=\"w14\"><w:drawing><v:rect/></w:drawing></mc:Choice>" +
                "<mc:Fallback><w:pict><v:textbox/></w:pict></mc:Fallback>" +
                "</mc:AlternateContent></w:r>" +
                "</w:p>";
                var p = new DocumentFormat.OpenXml.Wordprocessing.Paragraph(xml);
                Console.WriteLine("Constructed Paragraph without issues.");

                Console.WriteLine("Accessing first child of Paragraph...");
                var r = p.FirstChild;
                Console.WriteLine("No NullReferenceException thrown out anymore.");
            }
            catch (NullReferenceException ex)
            {
                Assert.Fail(string.Format("{0} thrown out unexpected.\n{1}", ex.GetType().FullName, ex.ToString()));
            }
        }

        [Arguments(TestAssets.TestDataStorage.V2FxTestFiles.BugRegression._680607HelloO14)]
        [Test]

        // [Description("Office14: 680607")]
        public void Bug680607_SaveOutWord14Beta2File(string path)
        {
            using (var testfile = TestAssets.OpenFile(path, true))
            {
                using (var package = testfile.Open(true))
                {
                    // <w:fonts xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                    // xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                    // xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                    // xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14">
                    //   ....
                    // </w:fonts>
                    var fontTablePart = (package as WordprocessingDocument).MainDocumentPart.GetPartsOfType<FontTablePart>().First();
                    var fonts = fontTablePart.Fonts;

                    // check if mc:Ignorable="w14" and if there is an attribute named xmlns:w14
                    var ignorable = fonts.GetAttributes().Where(a => a.LocalName == "Ignorable" && a.Value == "w14").FirstOrDefault();
                    if (ignorable == default(OpenXmlAttribute))
                    {
                        Assert.Fail(string.Format("No mc:Ignorable attribute with value {0} exists", "w14"));
                    }
                    else
                    {
                        Console.WriteLine("mc:Ignorable attribute with value {0} exists", "w14");
                    }

                    var w14ns = fonts.OuterXml.Contains(@"xmlns:w14=""http://schemas.microsoft.com/office/word/2010/wordml");
                    if (!w14ns)
                    {
                        Assert.Fail("No w14 namespace declaration found.");
                    }
                    else
                    {
                        Console.WriteLine("w14 namespace declaration found on fonts element.");
                    }
                }

                using (var package = testfile.Open(false))
                {
                    // <w:fonts mc:Ignorable="w14" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                    //   ....
                    // </w>
                    var fontTablePart = (package as WordprocessingDocument).MainDocumentPart.GetPartsOfType<FontTablePart>().First();
                    var fonts = fontTablePart.Fonts;

                    // check if mc:Ignorable="w14" and if there is an attribute named xmlns:w14
                    var ignorable = fonts.GetAttributes().Where(a => a.LocalName == "Ignorable" && a.Value == "w14").FirstOrDefault();
                    if (ignorable == default(OpenXmlAttribute))
                    {
                        Assert.Fail(string.Format("No mc:Ignorable attribute with value {0} exists", "w14"));
                    }
                    else
                    {
                        Console.WriteLine("mc:Ignorable attribute with value {0} exists", "w14");
                    }

                    var w14ns = fonts.OuterXml.Contains(@"xmlns:w14=""http://schemas.microsoft.com/office/word/2010/wordml");
                    if (!w14ns)
                    {
                        Assert.Fail("No w14 namespace declaration found.");
                    }
                    else
                    {
                        Console.WriteLine("w14 namespace declaration found on fonts element.");
                    }
                }
            }
        }

        [Test]

        // [Description("671248")]
        public async Task Bug671248_ExtendedAndMcAttributesAfterConstructingWithOuterXml()
        {
            var paragraphXml = "<w:p xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14\" "
                + "xmlns:w14=\"http://schemas.microsoft.com/office/word/2007/5/30/wordml\" "
                + "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" "
                + "w14:paraId=\"017B6C57\" w14:editId=\"32F17AD3\" w:rsidR=\"00A35C47\"  />";
            var p = new DocumentFormat.OpenXml.Wordprocessing.Paragraph(paragraphXml);
            await Assert.That(p.MCAttributes).IsNotNull();
            await Assert.That(p.NamespaceDeclarations.Count()).IsEqualTo(3);    // mc, w14, w
            await Assert.That(p.GetAttributes().Count).IsEqualTo(4);        // w:rsidR, w14:paraId, w14:editId, mc:Ignorable
            await Assert.That(p.ExtendedAttributes.Count()).IsEqualTo(2);   // w14:paraId, w14:editId
        }

        #endregion Bug Regression
    }
}
