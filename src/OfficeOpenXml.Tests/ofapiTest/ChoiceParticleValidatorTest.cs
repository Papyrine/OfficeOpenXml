// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Presentation;
using OfficeOpenXml.Spreadsheet;
using OfficeOpenXml.Validation;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests
{
    /// <summary>
    /// This is a test class for ChoiceParticleValidatorTest and is intended
    /// to contain all ChoiceParticleValidatorTest Unit Tests
    /// </summary>
    public class ChoiceParticleValidatorTest
    {
        const FileFormatVersions Version = FileFormatVersions.Office2007;

        [Test]
        public async Task TestSimpleChoice4()
        {
            var log = new ValidationLog();
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var rRowColumn = new RevisionRowColumn();
            var particleConstraint = rRowColumn.Metadata.Particle.Particle.Build(FileFormatVersions.Office2007);
            var target = particleConstraint.ParticleValidator as ChoiceParticleValidator;
            validationContext.Stack.Push(element: rRowColumn);

            // <xsd:complexType name="CT_RevisionRowColumn">
            //  <xsd:choice minOccurs="0" maxOccurs="unbounded">
            //    <xsd:element name="undo" type="CT_UndoInfo" minOccurs="0" maxOccurs="unbounded">
            //    <xsd:element name="rcc" type="CT_RevisionCellChange" minOccurs="0" maxOccurs="unbounded">
            //    <xsd:element name="rfmt" type="CT_RevisionFormatting" minOccurs="0" maxOccurs="unbounded">
            //  </xsd:choice>
            // </xsd:complexType>

            // ***** good case ******

            // empty is OK
            log.Validate(target, validationContext);

            rRowColumn.AppendChild(new RevisionCellChange());
            log.Validate(target, validationContext);

            // duplicate is ok
            rRowColumn.AppendChild(new RevisionCellChange());
            log.Validate(target, validationContext);

            // more is ok
            rRowColumn.AppendChild(new RevisionFormat());
            log.Validate(target, validationContext);

            // more is ok
            rRowColumn.AppendChild(new Undo());
            log.Validate(target, validationContext);

            // ***** error case ******

            // first is invalid
            errorChild = rRowColumn.PrependChild(new Paragraph());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // invalid child in middle
            rRowColumn.RemoveChild(errorChild);
            errorChild = rRowColumn.InsertBefore(new Paragraph(), rRowColumn.LastChild);
            log.Validate(target, validationContext);

            validationContext.Clear();

            // invalid child in last
            rRowColumn.RemoveChild(errorChild);
            errorChild = rRowColumn.AppendChild(new Paragraph());
            log.Validate(target, validationContext);

            await Verify(log.ToString());
        }

        [Test]
        public async Task TestSimpleChoice3()
        {
            var log = new ValidationLog();
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var ffData = new FormFieldData();
            var particleConstraint = ffData.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as ChoiceParticleValidator;
            validationContext.Stack.Push(element: ffData);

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
            log.Validate(target, validationContext);

            ffData.AppendChild(new FormFieldName());
            log.Validate(target, validationContext);

            // dup element
            ffData.AppendChild(new FormFieldName());
            log.Validate(target, validationContext);

            ffData.RemoveAllChildren();
            ffData.AppendChild(new StatusText());
            log.Validate(target, validationContext);

            // 2 element
            ffData.AppendChild(new HelpText());
            log.Validate(target, validationContext);

            // dup element
            ffData.AppendChild(new HelpText());
            log.Validate(target, validationContext);

            // more element
            ffData.AppendChild(new Enabled());
            log.Validate(target, validationContext);

            // more element
            ffData.AppendChild(new CheckBox());
            log.Validate(target, validationContext);

            // more element
            ffData.AppendChild(new TextInput());
            log.Validate(target, validationContext);

            // ***** error case ******
            ffData.RemoveAllChildren();
            ffData.AppendChild(new HelpText());
            ffData.AppendChild(new CheckBox());

            // first is invalid
            errorChild = ffData.PrependChild(new Paragraph());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // invalid child in middle
            ffData.RemoveChild(errorChild);
            errorChild = ffData.InsertBefore(new Paragraph(), ffData.LastChild);
            log.Validate(target, validationContext);

            validationContext.Clear();

            // invalid child in last
            ffData.RemoveChild(errorChild);
            errorChild = ffData.AppendChild(new Paragraph());
            log.Validate(target, validationContext);

            await Verify(log.ToString());
        }

        [Test]
        public async Task TestSimpleChoice2()
        {
            var log = new ValidationLog();
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var bldSub = new BuildSubElement();
            var particleConstraint = bldSub.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as ChoiceParticleValidator;
            validationContext.Stack.Push(element: bldSub);

            // <xsd:complexType name="CT_AnimationGraphicalObjectBuildProperties">
            //  <xsd:choice>
            //    <xsd:element name="bldDgm" type="CT_AnimationDgmBuildProperties">
            //    <xsd:element name="bldChart" type="CT_AnimationChartBuildProperties">
            //  </xsd:choice>
            // </xsd:complexType>

            // ***** good case ******
            bldSub.AppendChild(new Drawing.BuildChart());
            log.Validate(target, validationContext);

            bldSub.RemoveAllChildren();
            bldSub.AppendChild(new Drawing.BuildDiagram());
            log.Validate(target, validationContext);

            // ***** error case ******

            // empty
            bldSub.RemoveAllChildren();
            log.Validate(target, validationContext);

            validationContext.Clear();

            // both element are exist
            bldSub.Append(new Drawing.BuildChart(), new Drawing.BuildDiagram());
            errorChild = bldSub.LastChild;
            log.Validate(target, validationContext);

            validationContext.Clear();

            // first is invalid
            errorChild = bldSub.PrependChild(new Paragraph());
            log.Validate(target, validationContext);

            await Verify(log.ToString());
        }

        [Test]
        public async Task TestSimpleChoice()
        {
            var log = new ValidationLog();
            var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());
            OpenXmlElement errorChild;

            var fldChar = new FieldChar();
            var particleConstraint = fldChar.Metadata.Particle.Particle.Build(Version);
            var target = particleConstraint.ParticleValidator as ChoiceParticleValidator;
            validationContext.Stack.Push(element: fldChar);

            // <xsd:complexType name="CT_FldChar">
            //  <xsd:choice>
            //    <xsd:element name="fldData" type="CT_Text" minOccurs="0" maxOccurs="1">
            //    <xsd:element name="ffData" type="CT_FFData" minOccurs="0" maxOccurs="1">
            //    <xsd:element name="numberingChange" type="CT_TrackChangeNumbering" minOccurs="0">
            //  </xsd:choice>
            // </xsd:complexType>

            // ***** good case ******
            log.Validate(target, validationContext);

            fldChar.AppendChild(new FieldData());
            log.Validate(target, validationContext);

            fldChar.RemoveAllChildren();
            fldChar.AppendChild(new FormFieldData());
            log.Validate(target, validationContext);

            fldChar.RemoveAllChildren();
            fldChar.AppendChild(new NumberingChange());
            log.Validate(target, validationContext);

            // ***** error case ******

            // 1st is invalid
            errorChild = fldChar.PrependChild(new Paragraph());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // second is invalid
            fldChar.RemoveChild(errorChild);
            errorChild = fldChar.AppendChild(new Paragraph());
            log.Validate(target, validationContext);

            validationContext.Clear();

            // dup first child
            fldChar.RemoveAllChildren();
            fldChar.Append(new FieldData(), new FieldData());
            errorChild = fldChar.LastChild;
            log.Validate(target, validationContext);

            validationContext.Clear();

            // two different
            fldChar.RemoveAllChildren();
            fldChar.Append(new FieldData(), new FormFieldData());
            errorChild = fldChar.LastChild;
            log.Validate(target, validationContext);

            validationContext.Clear();

            // two different
            fldChar.RemoveAllChildren();
            fldChar.Append(new FormFieldData(), new FieldData());
            errorChild = fldChar.LastChild;
            log.Validate(target, validationContext);

            await Verify(log.ToString());
        }
    }
}
