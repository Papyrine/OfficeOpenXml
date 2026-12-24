// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Packaging;
using OfficeOpenXml.Tests.FootnoteColumnsClass;
using W15 = OfficeOpenXml.Office2013.Word;

namespace OfficeOpenXml.Tests.FootnoteColumns
{
    /// <summary>
    /// Test for Footnote Column
    /// </summary>
    public class FootnoteColumnsTest :
        ConformanceTestBase<GeneratedDocument, WordprocessingDocument, W15.FootnoteColumns>
    {
        const int OriginalValue = 4;
        const int ModifiedValue = 99;

        /// <summary>
        /// Document Read/Write Test for FootnoteColumns
        /// </summary>
        [Test]
        public async Task FootnoteColumnsReadWriteTest() => await SimpleReadWriteTest(
                async (e) =>
                {
                    await Assert.That(e.Val.Value).IsEqualTo(OriginalValue);
                },
                (e) =>
                {
                    e.Val.Value = ModifiedValue;
                },
                async (e) =>
                {
                    await Assert.That(e.Val.Value).IsEqualTo(ModifiedValue);
                });
    }
}
