// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Tests.FootnoteColumnsClass;

using W15 = DocumentFormat.OpenXml.Office2013.Word;

namespace DocumentFormat.OpenXml.Tests.FootnoteColumns
{
    /// <summary>
    /// Test for Footnote Column
    /// </summary>
    public class FootnoteColumnsTest :
        ConformanceTestBase<GeneratedDocument, WordprocessingDocument, W15.FootnoteColumns>
    {
        private const int OriginalValue = 4;
        private const int ModifiedValue = 99;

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
