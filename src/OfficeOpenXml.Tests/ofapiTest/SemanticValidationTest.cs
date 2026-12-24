// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Collections.Generic;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// SemanticValidationTest
    /// </summary>
    public class SemanticValidationTest
    {
        private static bool ErrorShowsUp(IEnumerable<ValidationErrorInfo> errors, string errorDescription)
        {
            var errShowsUp = false;
            foreach (var error in errors)
            {
                if (error.Description == "Attribute 'totalsRowLabel' should be absent when the value of attribute 'totalsRowFunction' is 'custom'.")
                {
                    errShowsUp = true;
                    break;
                }
            }

            return errShowsUp;
        }

        /// <summary>
        /// Category1_14Test.
        /// </summary>
        [Test]
        public async Task Category1_14Test()
        {
            var o12Validator = new OpenXmlValidator(FileFormatVersions.Office2007);
            var o14Validator = new OpenXmlValidator(FileFormatVersions.Office2010);

            var column = new TableColumn();

            column.TotalsRowFunction = TotalsRowFunctionValues.Custom;
            await Assert.That(ErrorShowsUp(o12Validator.Validate(column), "Attribute 'totalsRowLabel' should be absent when the value of attribute 'totalsRowFunction' is 'custom'.")).IsFalse();
            await Assert.That(ErrorShowsUp(o14Validator.Validate(column), "Attribute 'totalsRowLabel' should be absent when the value of attribute 'totalsRowFunction' is 'custom'.")).IsFalse();

            column.TotalsRowLabel = "somevalue";
            await Assert.That(ErrorShowsUp(o12Validator.Validate(column), "Attribute 'totalsRowLabel' should be absent when the value of attribute 'totalsRowFunction' is 'custom'.")).IsTrue();
            await Assert.That(ErrorShowsUp(o14Validator.Validate(column), "Attribute 'totalsRowLabel' should be absent when the value of attribute 'totalsRowFunction' is 'custom'.")).IsTrue();
        }

        /// <summary>
        /// UT4Bug683087.
        /// </summary>
        [Test]
        public async Task UT4Bug683087()
        {
            var sf = new DocumentFormat.OpenXml.Spreadsheet.ServerFormat();
            sf.Culture = "test";
            sf.Format = "test";
            var errors = new OpenXmlValidator(FileFormatVersions.Office2010).Validate(sf);

            await Assert.That(errors).HasSingleItem();
        }
    }
}
