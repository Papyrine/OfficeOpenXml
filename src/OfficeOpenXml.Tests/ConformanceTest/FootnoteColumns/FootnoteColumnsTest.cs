// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using static OfficeOpenXml.Tests.TestAssets;
using W15 = OfficeOpenXml.Office2013.Word;

namespace OfficeOpenXml.Tests.FootnoteColumns;

/// <summary>
/// Test for Footnote Column
/// </summary>
public class FootnoteColumnsTest :
    ConformanceTestBase<WordprocessingDocument, W15.FootnoteColumns>
{
    const int originalValue = 4;
    const int modifiedValue = 99;

    /// <summary>
    /// Document Read/Write Test for FootnoteColumns
    /// </summary>
    [Test]
    public Task FootnoteColumnsReadWriteTest() => SimpleReadWriteTest(
        Generated.FootnoteColumns,
        async e =>
        {
            await Assert.That(e.Val!.Value).IsEqualTo(originalValue);
        },
        e =>
        {
            e.Val!.Value = modifiedValue;
        },
        async e =>
        {
            await Assert.That(e.Val!.Value).IsEqualTo(modifiedValue);
        });
}
