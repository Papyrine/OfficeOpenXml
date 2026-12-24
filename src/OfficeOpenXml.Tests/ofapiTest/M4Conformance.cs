// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using static DocumentFormat.OpenXml.Tests.TestAssets;

namespace DocumentFormat.OpenXml.Tests
{
    public class M4Conformance
    {
        /// <summary>
        /// O14OnlyElesInO12.
        /// </summary>
        [Test]
        public async Task O14OnlyElesInO12()
        {
            var eb = new EndBorder();
            await Assert.That(eb.IsInVersion(FileFormatVersions.Office2010)).IsTrue();
            await Assert.That(eb.IsInVersion(FileFormatVersions.Office2007)).IsFalse();

            await Assert.That(eb.Metadata.Availability).IsEqualTo(FileFormatVersions.Office2010);
        }

        /// <summary>
        /// O14ElesInO14.
        /// </summary>
        [Test]
        public async Task O14ElesInO14()
        {
            var eb = new EndBorder();
            await Assert.That(eb.IsInVersion(FileFormatVersions.Office2010)).IsTrue();
            await Assert.That(eb.IsInVersion(FileFormatVersions.Office2007)).IsFalse();

            await Assert.That(eb.Metadata.Availability).IsEqualTo(FileFormatVersions.Office2010);
        }

        /// <summary>
        /// LoadExt.
        /// </summary>
        [Test]
        public async Task LoadExt()
        {
            using (var stream = GetStream(TestFiles.Excel14))
            using (var doc = SpreadsheetDocument.Open(stream, false))
            {
                var ele14 = doc.WorkbookPart.RootElement.LastChild.First().First();
                await Assert.That(ele14 is DocumentFormat.OpenXml.Office2010.Excel.WorkbookProperties).IsTrue();
            }
        }

        [Test]
        public async Task LoadExt2()
        {
            using (var stream = GetStream(TestFiles.Extlst))
            using (var doc = SpreadsheetDocument.Open(stream, false))
            {
                var ele14 = doc.WorkbookPart.GetPartById("rId1").GetPartById("rId2").GetPartById("rId1").RootElement.LastChild.FirstChild.FirstChild;
                await Assert.That(ele14 is DocumentFormat.OpenXml.Office2010.Drawing.Charts.PivotOptions).IsTrue();
            }
        }

        private void CopyFileStream(byte[] srcBuffer, string fileName)
        {
            using (var target = System.IO.File.Create(fileName))
            {
                using (var src = new System.IO.MemoryStream(srcBuffer, false))
                {
                    src.WriteTo(target);
                }
            }
        }
    }
}
