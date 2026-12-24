// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Tests.CommentExClass;
using DocumentFormat.OpenXml.Validation;
using static DocumentFormat.OpenXml.Tests.TestAssets;

namespace DocumentFormat.OpenXml.Tests.CommentEx
{
    public class CommentExTest
    {
        /// <summary>
        /// Office15TCM: xxxxx: OASys#283293: OOXML SDK : COMPS : Invalid format on CommentEx
        /// </summary>
        [Test]
        public async Task CommentExInvalidFormat()
        {
            using (var stream = GetStream(TestDataStorage.O15Conformance.WD.CommentExTest.Invalid_Word15Comments))
            using (var doc = WordprocessingDocument.Open(stream, false))
            {
                var validator = new OpenXmlValidator(FileFormatVersions.Office2013);
                var validateResults = validator.Validate(doc);

                await Assert.That(validateResults).IsEmpty();
            }
        }

        /// <summary>
        /// Verifies the editing test correctly updates the elements
        /// </summary>
        [Test]
        public async Task CommentEx02VerifyEdit()
        {
            using (var stream = new MemoryStream())
            {
                GeneratedDocument.Generate(stream);

                TestEntities.EditElements(stream);
                await TestEntities.VerifyElements(stream);
            }
        }

        /// <summary>
        /// Verifies deleted Content Control
        /// </summary>
        [Test]
        public async Task CommentEx04VerifyDelete()
        {
            using (var stream = new MemoryStream())
            {
                GeneratedDocument.Generate(stream);

                TestEntities.DeleteElements(stream);
                await TestEntities.VerifyDeletedElements(stream);
            }
        }
    }
}
