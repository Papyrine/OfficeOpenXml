// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Validation.Semantic;

using Excel = DocumentFormat.OpenXml.Spreadsheet;
using Word = DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests
{
    public class SemanticConstraintTest
    {
        [Test]
        public async Task AttributeMinMaxConstraintTest()
        {
            var column = new Excel.Column();
            var context = new ValidationContext(new OpenXmlNamespaceResolver());
            context.Stack.Push(element: column);

            var constraint = new AttributeMinMaxConstraint(string.Empty, "min", string.Empty, "max");

            column.Max = 2;
            column.Min = 1;
            await Assert.That(constraint.ValidateCore(context)).IsNull(); // max > min, should pass validation

            column.Max = 2;
            column.Min = 2;
            await Assert.That(constraint.ValidateCore(context)).IsNull(); // max == min, should pass validation

            column.Max = 2;
            column.Min = 3;
            await Assert.That(constraint.ValidateCore(context)).IsNotNull(); // max < min, validation should be failed.
        }

        [Test]
        public async Task AttributePairConstraintTest()
        {
            var moveFromRangeStart = new Word.MoveFromRangeStart();
            var context = new ValidationContext(new OpenXmlNamespaceResolver());
            context.Stack.Push(element: moveFromRangeStart);

            var constraint = new AttributePairConstraint("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "colFirst", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "colLast");

            moveFromRangeStart.ColumnFirst = 1;
            moveFromRangeStart.ColumnLast = 2;
            await Assert.That(constraint.ValidateCore(context)).IsNull();

            moveFromRangeStart.RemoveAttribute("colFirst", "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
            moveFromRangeStart.ColumnLast = 2;
            await Assert.That(constraint.ValidateCore(context)).IsNotNull();

            moveFromRangeStart.ColumnFirst = 1;
            moveFromRangeStart.RemoveAttribute("colLast", "http://schemas.openxmlformats.org/wordprocessingml/2006/main");
            await Assert.That(constraint.ValidateCore(context)).IsNotNull();

            moveFromRangeStart.ColumnFirst = null;
            moveFromRangeStart.ColumnLast = null;
            await Assert.That(constraint.ValidateCore(context)).IsNull();
        }
    }
}
