// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Linq;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using static DocumentFormat.OpenXml.Tests.TestAssets;

namespace DocumentFormat.OpenXml.Tests
{
    public class TestOffice2016
    {
        [Test]
        [Arguments(TestFiles.Of16_10_symex_docx)]
        public async Task OF16_007_SymEx(string name)
        {
            using (var stream = GetStream(name))
            using (var wDoc = WordprocessingDocument.Open(stream, false))
            {
                var v = new OpenXmlValidator(FileFormatVersions.Office2016);
                var errors = v.Validate(wDoc);

                await Assert.That(errors).IsEmpty();
            }
        }

#if FALSE
        [Test]
        [Arguments(TestFiles.Of16_09_unknownelement_docx)]
        public async Task OF16_006_AccessChartPart_IntentionalUnknownElement(string name)
        {
            using (var stream = GetStream(name))
            using (var wDoc = WordprocessingDocument.Open(stream, false))
            {
                var mainDocPart = wDoc.MainDocumentPart;
                var extChartPart = mainDocPart.ExtendedChartParts.First();
                var chartSpace = extChartPart.ChartSpace;

                await Assert.That(chartSpace.GetType().ToString()).IsEqualTo("DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing.ChartSpace");

                var hasUnknownElement = TestIfHasUnknownElement(chartSpace);
                if (hasUnknownElement)
                {
                    var s = DumpOpenXmlObjectTree(chartSpace);
                    await Assert.That(s).IsNotEqualTo("HasUnknownElement"); // if UnknownElement were not expected, this would fail.  s contains dump of the object graph
                }
            }
        }

        [Test]
        [Arguments(TestFiles.Of16_01_docx)]
        [Arguments(TestFiles.Of16_02_docx)]
        [Arguments(TestFiles.Of16_03_docx)]
        [Arguments(TestFiles.Of16_04_docx)]
        [Arguments(TestFiles.Of16_05_docx)]
        [Arguments(TestFiles.Of16_06_docx)]
        [Arguments(TestFiles.Of16_07_docx)]
        public async Task OF16_005_AccessChartPart(string name)
        {
            using (var stream = GetStream(name))
            using (var wDoc = WordprocessingDocument.Open(stream, false))
            {
                var mainDocPart = wDoc.MainDocumentPart;
                var extChartPart = mainDocPart.ExtendedChartParts.First();
                var chartSpace = extChartPart.ChartSpace;
                await Assert.That(chartSpace.GetType().ToString()).IsEqualTo("DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing.ChartSpace");
                var hasUnknownElement = TestIfHasUnknownElement(chartSpace);
                if (hasUnknownElement)
                {
                    var s = DumpOpenXmlObjectTree(chartSpace);
                    await Assert.That(s).IsEqualTo("HasUnknownElement"); // this will fail.  s contains a dump of the object graph
                }
            }
        }
#endif

        [Test]
        [Arguments(TestFiles.Of16_01_pptx)]
        [Arguments(TestFiles.Of16_02_pptx)]
        [Arguments(TestFiles.Of16_03_pptx)]

        public async Task OF16_004_ValidatePptx_2013(string name)
        {
            using (var stream = GetStream(name))
            using (var pDoc = PresentationDocument.Open(stream, false))
            {
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errors = v.Validate(pDoc);

                await Assert.That(errors).IsEmpty();
            }
        }

        [Test]
        [Arguments(TestFiles.Of16_01_docx)]
        [Arguments(TestFiles.Of16_02_docx)]
        [Arguments(TestFiles.Of16_03_docx)]
        [Arguments(TestFiles.Of16_04_docx)]
        [Arguments(TestFiles.Of16_05_docx)]
        [Arguments(TestFiles.Of16_06_docx)]
        [Arguments(TestFiles.Of16_07_docx)]
        [Arguments(TestFiles.Of16_08_docx)]

        public async Task OF16_003_ValidateDocx_2013(string name)
        {
            using (var stream = GetStream(name))
            using (var wDoc = WordprocessingDocument.Open(stream, false))
            {
                var v = new OpenXmlValidator(FileFormatVersions.Office2013);
                var errors = v.Validate(wDoc);

                await Assert.That(errors).IsEmpty();
            }
        }

        [Test]
        [Arguments(TestFiles.Of16_01_pptx)]
        [Arguments(TestFiles.Of16_02_pptx)]
        [Arguments(TestFiles.Of16_03_pptx)]

        public async Task OF16_002_ValidatePptx_2016(string name)
        {
            using (var stream = GetStream(name))
            using (var pDoc = PresentationDocument.Open(stream, false))
            {
                var v = new OpenXmlValidator(FileFormatVersions.Office2016);
                var errors = v.Validate(pDoc);

                await Assert.That(errors).IsEmpty();
            }
        }

        [Test]
        [Arguments(TestFiles.Of16_01_docx)]
        [Arguments(TestFiles.Of16_02_docx)]
        [Arguments(TestFiles.Of16_03_docx)]
        [Arguments(TestFiles.Of16_04_docx)]
        [Arguments(TestFiles.Of16_05_docx)]
        [Arguments(TestFiles.Of16_06_docx)]
        [Arguments(TestFiles.Of16_07_docx)]
        [Arguments(TestFiles.Of16_08_docx)]

        public async Task OF16_001_ValidateDocx_2016(string name)
        {
            using (var stream = GetStream(name))
            using (var wDoc = WordprocessingDocument.Open(stream, false))
            {
                var v = new OpenXmlValidator(FileFormatVersions.Office2016);
                var errors = v.Validate(wDoc);

                await Assert.That(errors).IsEmpty();
            }
        }

        private bool TestIfHasUnknownElement(OpenXmlElement element)
        {
            if (element.GetType().ToString().Contains("OpenXmlUnknownElement"))
            {
                return true;
            }

            foreach (var item in element.Elements())
            {
                if (TestIfHasUnknownElement(item))
                {
                    return true;
                }
            }

            return false;
        }

        private static string DumpOpenXmlObjectTree(OpenXmlElement startElement)
        {
            void DumpOpenXmlObjectTreeRecursive(OpenXmlElement element, StringBuilder sb)
            {
                var depth = element.Ancestors().Count();

                sb.Append(string.Empty.PadRight(depth * 2));
                sb.AppendLine(element.GetType().FullName);

                foreach (var item in element.Elements())
                {
                    DumpOpenXmlObjectTreeRecursive(item, sb);
                }
            }

            var result = new StringBuilder();

            DumpOpenXmlObjectTreeRecursive(startElement, result);

            return result.ToString();
        }
    }
}
