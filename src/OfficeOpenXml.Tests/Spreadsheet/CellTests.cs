// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace DocumentFormat.OpenXml.Tests
{
    public class CellTests
    {
        public enum Value
        {
            Number,
            Boolean,
            Date,
        }

        // Numbers
        [Arguments("StringValue", Value.Number, false)]
        [Arguments("1", Value.Number, true)]
        [Arguments("1.0", Value.Number, true)]
        [Arguments("-1.0", Value.Number, true)]
        [Arguments("9.999E+307", Value.Number, true)]
        [Arguments("-2.4E-6", Value.Number, true)]

        // Boolean
        [Arguments("false", Value.Boolean, true)]
        [Arguments("False", Value.Boolean, false)]
        [Arguments("true", Value.Boolean, true)]
        [Arguments("True", Value.Boolean, false)]
        [Arguments("other", Value.Boolean, false)]
        [Arguments("0", Value.Boolean, true)]
        [Arguments("1", Value.Boolean, true)]

        // Dates
        [Arguments("DateValue", Value.Date, false)]
        [Arguments("2017-11-28T12:25:02.123+00:00", Value.Date, true)]
        [Arguments("2017-11-28T12:25:02.123", Value.Date, true)]
        [Arguments("2017-11-28T12:25:02.000", Value.Date, true)]
        [Arguments("2017-11-28T12:25:02.000+00:00", Value.Date, true)]
        [Test]
        public async Task CellValidationTest(string value, Value type, bool isValid)
        {
            var cell = new Cell
            {
                CellValue = new CellValue(value),
                DataType = GetCellValue(type),
            };

            var validator = new OpenXmlValidator();
            var results = validator.Validate(cell);

            if (isValid)
            {
                await Assert.That(results).IsEmpty();
            }
            else
            {
                await Assert.That(results).HasSingleItem();
            }
        }

        private static CellValues GetCellValue(Value value) => value switch
        {
            Value.Number => CellValues.Number,
            Value.Boolean => CellValues.Boolean,
            Value.Date => CellValues.Date,
            _ => throw new System.NotImplementedException(),
        };

        // Boolean
        [Arguments(false, Value.Boolean, true)]
        [Arguments(true, Value.Boolean, true)]
        [Test]
        public async Task CellBooleanValueValidationTest(bool value, Value type, bool isValid)
        {
            var cell = new Cell
            {
                CellValue = new CellValue(value),
                DataType = GetCellValue(type),
            };

            var validator = new OpenXmlValidator();
            var results = validator.Validate(cell);

            if (isValid)
            {
                await Assert.That(results).IsEmpty();
            }
            else
            {
                await Assert.That(results).HasSingleItem();
            }
        }
    }
}
