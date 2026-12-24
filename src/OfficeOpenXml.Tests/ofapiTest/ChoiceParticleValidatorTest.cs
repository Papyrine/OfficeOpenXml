// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Validation.Schema;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// This is a test class for ChoiceParticleValidatorTest and is intended
    /// to contain all ChoiceParticleValidatorTest Unit Tests
    /// </summary>
    public class ChoiceParticleValidatorTest
    {
        private const FileFormatVersions Version = FileFormatVersions.Office2007;

        [Test]
        public async Task TestSimpleChoice4()
        {
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var rRowColumn = new RevisionRowColumn();
            var particleConstraint = rRowColumn.Metadata.Particle.Particle.Build(FileFormatVersions.Office2007);
            var target = particleConstraint.ParticleValidator as ChoiceParticleValidator;
            validationContext.Stack.Push(element: rRowColumn);
            var expected = rRowColumn;

            // <xsd:complexType name="CT_RevisionRowColumn">
            //  <xsd:choice minOccurs="0" maxOccurs="unbounded">
            //    <xsd:element name="undo" type="CT_UndoInfo" minOccurs="0" maxOccurs="unbounded">
            //    <xsd:element name="rcc" type="CT_RevisionCellChange" minOccurs="0" maxOccurs="unbounded">
            //    <xsd:element name="rfmt" type="CT_RevisionFormatting" minOccurs="0" maxOccurs="unbounded">
            //  </xsd:choice>
            // </xsd:complexType>

            // ***** good case ******

            // empty is OK
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            rRowColumn.AppendChild(new RevisionCellChange());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // duplicate is ok
            rRowColumn.AppendChild(new RevisionCellChange());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // more is ok
            rRowColumn.AppendChild(new RevisionFormat());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // more is ok
            rRowColumn.AppendChild(new Undo());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // ***** error case ******

            // first is invalid
            errorChild = rRowColumn.PrependChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":undo");
            await Assert.That(validationContext.Errors[0].Description).Contains(":rfmt");

            validationContext.Clear();

            // invalid child in middle
            rRowColumn.RemoveChild(errorChild);
            errorChild = rRowColumn.InsertBefore(new Paragraph(), rRowColumn.LastChild);
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":undo");
            await Assert.That(validationContext.Errors[0].Description).Contains(":rfmt");

            validationContext.Clear();

            // invalid child in last
            rRowColumn.RemoveChild(errorChild);
            errorChild = rRowColumn.AppendChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":undo");
            await Assert.That(validationContext.Errors[0].Description).Contains(":rfmt");
        }

        [Test]
        public async Task TestSimpleChoice3()
        {
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var ffData = new FormFieldData();
            var particleConstraint = ffData.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as ChoiceParticleValidator;
            validationContext.Stack.Push(element: ffData);
            var expected = ffData;

            // <xs:complexType name="CT_FFData">
            //  <xs:choice maxOccurs="unbounded">
            //    <xs:element name="name" type="CT_FFName">
            //    <xs:element name="enabled" type="CT_OnOff">
            //    <xs:element name="calcOnExit" type="CT_OnOff">
            //    <xs:element name="entryMacro" type="CT_MacroName" minOccurs="0" maxOccurs="1">
            //    <xs:element name="exitMacro" type="CT_MacroName" minOccurs="0" maxOccurs="1">
            //    <xs:element name="helpText" type="CT_FFHelpText" minOccurs="0" maxOccurs="1">
            //    <xs:element name="statusText" type="CT_FFStatusText" minOccurs="0" maxOccurs="1">
            //    <xs:choice>
            //      <xs:element name="checkBox" type="CT_FFCheckBox">
            //      <xs:element name="ddList" type="CT_FFDDList">
            //      <xs:element name="textInput" type="CT_FFTextInput">
            //    </xs:choice>
            //  </xs:choice>
            // </xs:complexType>

            // ***** good case ******

            // empty is ok, as there are child with minOccurs="0"
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            ffData.AppendChild(new FormFieldName());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // dup element
            ffData.AppendChild(new FormFieldName());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            ffData.RemoveAllChildren();
            ffData.AppendChild(new StatusText());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // 2 element
            ffData.AppendChild(new HelpText());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // dup element
            ffData.AppendChild(new HelpText());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // more element
            ffData.AppendChild(new Enabled());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // more element
            ffData.AppendChild(new CheckBox());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // more element
            ffData.AppendChild(new TextInput());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // ***** error case ******
            ffData.RemoveAllChildren();
            ffData.AppendChild(new HelpText());
            ffData.AppendChild(new CheckBox());

            // first is invalid
            errorChild = ffData.PrependChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":name");
            await Assert.That(validationContext.Errors[0].Description).Contains(":textInput");

            validationContext.Clear();

            // invalid child in middle
            ffData.RemoveChild(errorChild);
            errorChild = ffData.InsertBefore(new Paragraph(), ffData.LastChild);
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":name");
            await Assert.That(validationContext.Errors[0].Description).Contains(":textInput");

            validationContext.Clear();

            // invalid child in last
            ffData.RemoveChild(errorChild);
            errorChild = ffData.AppendChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":name");
            await Assert.That(validationContext.Errors[0].Description).Contains(":textInput");
        }

        [Test]
        public async Task TestSimpleChoice2()
        {
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var bldSub = new BuildSubElement();
            var particleConstraint = bldSub.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as ChoiceParticleValidator;
            validationContext.Stack.Push(element: bldSub);
            var expected = bldSub;

            // <xsd:complexType name="CT_AnimationGraphicalObjectBuildProperties">
            //  <xsd:choice>
            //    <xsd:element name="bldDgm" type="CT_AnimationDgmBuildProperties">
            //    <xsd:element name="bldChart" type="CT_AnimationChartBuildProperties">
            //  </xsd:choice>
            // </xsd:complexType>

            // ***** good case ******
            bldSub.AppendChild(new Drawing.BuildChart());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            bldSub.RemoveAllChildren();
            bldSub.AppendChild(new Drawing.BuildDiagram());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // ***** error case ******

            // empty
            bldSub.RemoveAllChildren();
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_IncompleteContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":bldDgm");
            await Assert.That(validationContext.Errors[0].Description).Contains(":bldChart");

            validationContext.Clear();

            // both element are exist
            bldSub.Append(new Drawing.BuildChart(), new Drawing.BuildDiagram());
            errorChild = bldSub.LastChild;
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);

            validationContext.Clear();

            // first is invalid
            errorChild = bldSub.PrependChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":bldDgm");
            await Assert.That(validationContext.Errors[0].Description).Contains(":bldChart");
        }

        [Test]
        public async Task TestSimpleChoice()
        {
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var fldChar = new FieldChar();
            var particleConstraint = fldChar.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as ChoiceParticleValidator;
            validationContext.Stack.Push(element: fldChar);
            var expected = fldChar;

            // <xsd:complexType name="CT_FldChar">
            //  <xsd:choice>
            //    <xsd:element name="fldData" type="CT_Text" minOccurs="0" maxOccurs="1">
            //    <xsd:element name="ffData" type="CT_FFData" minOccurs="0" maxOccurs="1">
            //    <xsd:element name="numberingChange" type="CT_TrackChangeNumbering" minOccurs="0">
            //  </xsd:choice>
            // </xsd:complexType>

            // ***** good case ******
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            fldChar.AppendChild(new FieldData());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            fldChar.RemoveAllChildren();
            fldChar.AppendChild(new FormFieldData());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            fldChar.RemoveAllChildren();
            fldChar.AppendChild(new NumberingChange());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsTrue();

            // ***** error case ******

            // 1st is invalid
            errorChild = fldChar.PrependChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).Contains(":fldData");
            await Assert.That(validationContext.Errors[0].Description).Contains(":ffData");
            await Assert.That(validationContext.Errors[0].Description).Contains(":numberingChange");

            validationContext.Clear();

            // second is invalid
            fldChar.RemoveChild(errorChild);
            errorChild = fldChar.AppendChild(new Paragraph());
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);

            validationContext.Clear();

            // dup first child
            fldChar.RemoveAllChildren();
            fldChar.Append(new FieldData(), new FieldData());
            errorChild = fldChar.LastChild;
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);

            validationContext.Clear();

            // two different
            fldChar.RemoveAllChildren();
            fldChar.Append(new FieldData(), new FormFieldData());
            errorChild = fldChar.LastChild;
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);

            validationContext.Clear();

            // two different
            fldChar.RemoveAllChildren();
            fldChar.Append(new FormFieldData(), new FieldData());
            errorChild = fldChar.LastChild;
            target.Validate(validationContext);
            await Assert.That(validationContext.Valid).IsFalse();
            await Assert.That(validationContext.Errors).HasSingleItem();
            await Assert.That(validationContext.Errors[0].Node).IsSameReferenceAs(expected);
            await Assert.That(validationContext.Errors[0].RelatedNode).IsSameReferenceAs(errorChild);
            await Assert.That(validationContext.Errors[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(validationContext.Errors[0].Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(validationContext.Errors[0].Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);
        }
    }
}
