// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;


using System.Threading;
using System.Xml;
using DocumentFormat.OpenXml.Bibliography;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using static DocumentFormat.OpenXml.Tests.TestAssets;
using Sources = DocumentFormat.OpenXml.Bibliography.Sources;

namespace DocumentFormat.OpenXml.Tests
{
    public class OpenXmlValidatorTest
    {
        private OpenXmlValidator O12Validator { get; }

        private OpenXmlValidator O14Validator { get; }

        public OpenXmlValidatorTest()
        {
            O12Validator = new OpenXmlValidator(FileFormatVersions.Office2007);
            O14Validator = new OpenXmlValidator(FileFormatVersions.Office2010);
        }

        #region property validation

        /// <summary>
        /// A test for Validate(element) - validating boolean attribute.
        /// </summary>
        [Test]
        public async Task BooleanAttributeValidationTest()
        {
            // ***** good case ******
            // <xsd:complexType name="CT_Boolean">
            //  <xsd:attribute name="val" type="xsd:boolean" use="optional" default="true">
            // </xsd:complexType>
            var element = new DocumentFormat.OpenXml.Drawing.Charts.Overlay();

            // ***** good case ******
            element.Val = true;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = false;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "false";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "true";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "0";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "1";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val.InnerText = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The attribute value cannot be empty.");

            element.Val.InnerText = "FALSE";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value 'FALSE'. The string 'FALSE' is not a valid 'Boolean' value.");

            element.Val.InnerText = "off";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value 'off'. The string 'off' is not a valid 'Boolean' value.");

            element.Val.InnerText = "00";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value '00'. The string '00' is not a valid 'Boolean' value.");
        }

        /// <summary>
        /// A test for Validate(element) - validating byte attribute.
        /// </summary>
        [Test]
        public async Task SByteAttributeValidationTest()
        {
            // <xsd:simpleType name="ST_RotX">
            //  <xsd:restriction base="xsd:byte">
            //    <xsd:minInclusive value="-90" />
            //    <xsd:maxInclusive value="90" />
            //  </xsd:restriction>
            // </xsd:simpleType>

            // <xsd:complexType name="CT_RotX">
            //  <xsd:attribute name="val" type="ST_RotX" default="0">
            // </xsd:complexType>
            var element = new DocumentFormat.OpenXml.Drawing.Charts.RotateX();

            // ***** good case ******
            element.Val = 0;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = -10;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = -90;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 90;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val.InnerText = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value 'abc'. The string 'abc' is not a valid 'SByte' value.");

            // sbyte overflow
            element.Val.InnerText = "128";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value '128'. The string '128' is not a valid 'SByte' value.");

            // sbyte overflow
            element.Val.InnerText = "-129";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value '-129'. The string '-129' is not a valid 'SByte' value.");

            element.Val = -91;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to -90.");

            element.Val = 91;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxInclusive constraint failed. The value must be less than or equal to 90.");
        }

        /// <summary>
        /// A test for Validate(element) - validating unsignedByte attribute.
        /// </summary>
        [Test]
        public async Task ByteAttributeValidationTest()
        {
            // <xsd:simpleType name="ST_HoleSize">
            //  <xsd:restriction base="xsd:unsignedByte">
            //    <xsd:minInclusive value="10" />
            // *** Office 2007 defines this simple type to have a minimum value of greater than or equal to 1.
            //    <xsd:maxInclusive value="90" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_HoleSize">
            //  <xsd:attribute name="val" type="ST_HoleSize" default="10">
            // </xsd:complexType>
            var element = new DocumentFormat.OpenXml.Drawing.Charts.HoleSize();

            // ***** good case ******
            element.Val = 2;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 1;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 90;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val.InnerText = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value 'abc'. The string 'abc' is not a valid 'Byte' value.");

            // byte overflow
            element.Val.InnerText = "256";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value '256'. The string '256' is not a valid 'Byte' value.");

            // byte overflow
            element.Val.InnerText = "-1";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value '-1'. The string '-1' is not a valid 'Byte' value.");

            element.Val = 0;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to 1.");

            // element.Val = 9;
            // actual = O12Validator.Validate(element);
            // Assert.Equal(1, actual.Count());
            // Assert.Equal(ValidationErrorType.Schema, actual.First().ErrorType);
            // Assert.Equal("Sch_AttributeValueDataTypeDetailed", actual.First().Id);
            // Assert.True(actual.First().Description.EndsWith(" The MinInclusive constraint failed."));
            element.Val = 91;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxInclusive constraint failed. The value must be less than or equal to 90.");
        }

        /// <summary>
        /// A test for Validate(element) - validating short value.
        /// </summary>
        [Test]
        public async Task Int16ValueValidationTest()
        {
            // no such attribute in Ecma376
            // only one in element
            var element = new DocumentFormat.OpenXml.VariantTypes.VTShort();

            // ***** good case ******
            element.Text = "20";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = "+20";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = "-20";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = short.MinValue.ToString();
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = short.MaxValue.ToString();
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Text = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The element 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes:i2' has invalid value 'abc'. The string 'abc' is not a valid 'Int16' value.");

            // Int16 overflow
            element.Text = "65536";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The element 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes:i2' has invalid value '65536'. The string '65536' is not a valid 'Int16' value.");

            // Int16 overflow
            element.Text = "-65536";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The element 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes:i2' has invalid value '-65536'. The string '-65536' is not a valid 'Int16' value.");
        }

        /// <summary>
        /// A test for Validate(element) - validating unsignedShort attribute.
        /// </summary>
        [Test]
        public async Task UInt16AttributeValidationTest()
        {
            // <xsd:simpleType name="ST_HPercent">
            //  <xsd:restriction base="xsd:unsignedShort">
            //    <xsd:minInclusive value="5" />
            //    <xsd:maxInclusive value="500" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_HPercent">
            //  <xsd:attribute name="val" type="ST_HPercent" default="100">
            // </xsd:complexType>
            var element = new DocumentFormat.OpenXml.Drawing.Charts.HeightPercent();

            // ***** good case ******
            element.Val = 20;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 5;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 500;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val.InnerText = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value 'abc'. The string 'abc' is not a valid 'UInt16' value.");

            // UInt16 overflow
            element.Val.InnerText = "65536";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value '65536'. The string '65536' is not a valid 'UInt16' value.");

            // UInt16 overflow
            element.Val.InnerText = "-1";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value '-1'. The string '-1' is not a valid 'UInt16' value.");

            element.Val = 0;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to 5.");

            element.Val = 4;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to 5.");

            element.Val = 501;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxInclusive constraint failed. The value must be less than or equal to 500.");
        }

        /// <summary>
        /// A test for Validate(element) - validating Int32 attribute.
        /// </summary>
        [Test]
        public async Task Int32AttributeValidationTest()
        {
            // <xsd:simpleType name="ST_Angle">
            //  <xsd:restriction base="xsd:int" />
            // </xsd:simpleType
            // <xsd:simpleType name="ST_PositiveFixedAngle">
            //  <xsd:restriction base="ST_Angle">
            //    <xsd:minInclusive value="0" />
            //    <xsd:maxExclusive value="21600000" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_PositiveFixedAngle">
            //  <xsd:attribute name="val" type="ST_PositiveFixedAngle" use="required">
            // </xsd:complexType>
            var element = new Hue();

            // ***** good case ******
            element.Val = 0;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 100;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 21600000 - 1;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "0";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "+0";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "-0";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "100";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "+100";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val = new Int32Value();
            element.Val.InnerText = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value 'abc'. The string 'abc' is not a valid 'Int32' value.");

            element.Val = -1;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to 0.");

            element.Val = 21600000;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxExclusive constraint failed. The value must be less than 21600000.");

            element.Val = 21600000 * 2;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxExclusive constraint failed. The value must be less than 21600000.");

            // <xsd:simpleType name="ST_FixedAngle">
            //  </xsd:annotation>
            //  <xsd:restriction base="ST_Angle">
            //    <xsd:minExclusive value="-5400000" />
            //    <xsd:maxExclusive value="5400000" />
            //  </xsd:restriction>
            // </xsd:simpleType>

            // <xsd:complexType name="CT_OuterShadowEffect">
            //  <xsd:sequence>
            //    <xsd:group ref="EG_ColorChoice" minOccurs="1" maxOccurs="1"></xsd:group>
            //  </xsd:sequence>
            //  <xsd:attribute name="blurRad" type="ST_PositiveCoordinate" use="optional" default="0">
            //  <xsd:attribute name="dist" type="ST_PositiveCoordinate" use="optional" default="0">
            //  <xsd:attribute name="dir" type="ST_PositiveFixedAngle" use="optional" default="0">
            //  <xsd:attribute name="sx" type="ST_Percentage" use="optional" default="100000">
            //  <xsd:attribute name="sy" type="ST_Percentage" use="optional" default="100000">
            //  <xsd:attribute name="kx" type="ST_FixedAngle" use="optional" default="0">
            //  <xsd:attribute name="ky" type="ST_FixedAngle" use="optional" default="0">
            //  <xsd:attribute name="algn" type="ST_RectAlignment" use="optional" default="b">
            //  <xsd:attribute name="rotWithShape" type="xsd:boolean" use="optional" default="true">
            // </xsd:complexType>
            var outerShadow = new OuterShadow(new PresetColor() { Val = PresetColorValues.AliceBlue });

            // ***** good case ******
            outerShadow.HorizontalSkew = 0;
            actual = O12Validator.Validate(outerShadow);
            await Assert.That(actual).IsEmpty();

            outerShadow.HorizontalSkew = -5400000 + 1;
            actual = O12Validator.Validate(outerShadow);
            await Assert.That(actual).IsEmpty();

            outerShadow.HorizontalSkew = 5400000 - 1;
            actual = O12Validator.Validate(outerShadow);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            outerShadow.HorizontalSkew = new Int32Value();
            outerShadow.HorizontalSkew.InnerText = "abc";
            actual = O12Validator.Validate(outerShadow);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'kx' has invalid value 'abc'. The string 'abc' is not a valid 'Int32' value.");

            outerShadow.HorizontalSkew = -5400000;
            actual = O12Validator.Validate(outerShadow);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinExclusive constraint failed. The value must be greater than -5400000.");

            outerShadow.HorizontalSkew = 5400000;
            actual = O12Validator.Validate(outerShadow);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxExclusive constraint failed. The value must be less than 5400000.");

            outerShadow.HorizontalSkew = 5400000 * 2;
            actual = O12Validator.Validate(outerShadow);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxExclusive constraint failed. The value must be less than 5400000.");

            // <xsd:simpleType name="ST_TextBulletStartAtNum">
            //  <xsd:restriction base="xsd:int">
            //    <xsd:minInclusive value="1" />
            //    <xsd:maxInclusive value="32767" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_TextAutonumberBullet">
            //  <xsd:attribute name="type" type="ST_TextAutonumberScheme" use="required">
            //  <xsd:attribute name="startAt" type="ST_TextBulletStartAtNum" use="optional" default="1">
            // </xsd:complexType>
            var autoNum = new AutoNumberedBullet() { Type = TextAutoNumberSchemeValues.AlphaLowerCharacterParenBoth };

            // ***** good case ******

            // ***** good case ******
            autoNum.StartAt = 1;
            actual = O12Validator.Validate(autoNum);
            await Assert.That(actual).IsEmpty();

            autoNum.StartAt = 100;
            actual = O12Validator.Validate(autoNum);
            await Assert.That(actual).IsEmpty();

            autoNum.StartAt = 32767;
            actual = O12Validator.Validate(autoNum);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            autoNum.StartAt = new Int32Value();
            autoNum.StartAt.InnerText = "abc";
            actual = O12Validator.Validate(autoNum);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'startAt' has invalid value 'abc'. The string 'abc' is not a valid 'Int32' value.");

            autoNum.StartAt = -1;
            actual = O12Validator.Validate(autoNum);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to 1.");

            autoNum.StartAt = 0;
            actual = O12Validator.Validate(autoNum);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to 1.");

            autoNum.StartAt = 32767 + 1;
            actual = O12Validator.Validate(autoNum);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxInclusive constraint failed. The value must be less than or equal to 32767.");

            autoNum.StartAt = 32767 * 2;
            actual = O12Validator.Validate(autoNum);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxInclusive constraint failed. The value must be less than or equal to 32767.");
        }

        /// <summary>
        /// A test for Validate(element) - validating Int32 value.
        /// </summary>
        [Test]
        public async Task Int32ValueValidationTest()
        {
            // <xsd:simpleType name="ST_ColID">
            //    <xsd:restriction base="xsd:int">
            //      <xsd:minInclusive value="0" />
            //    </xsd:restriction>
            //  </xsd:simpleType>
            //  <xsd:simpleType name="ST_RowID">
            //    <xsd:restriction base="xsd:int">
            //      <xsd:minInclusive value="0" />
            //    </xsd:restriction>
            //  </xsd:simpleType>

            // <xsd:complexType name="CT_Marker">
            //    <xsd:sequence>
            //      <xsd:element name="col" type="ST_ColID">
            //      <xsd:element name="colOff" type="a:ST_Coordinate">
            //      <xsd:element name="row" type="ST_RowID">
            //      <xsd:element name="rowOff" type="a:ST_Coordinate">
            //    </xsd:sequence>
            //  </xsd:complexType>
            var element = new DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnId();

            // ***** good case ******
            element.Text = "0";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = "-00";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = "20";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = "+0020";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = int.MaxValue.ToString();
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Text = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The element 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing:col' has invalid value 'abc'. The string 'abc' is not a valid 'Int32' value.");

            // Int32 overflow
            element.Text = "2147483648";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The element 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing:col' has invalid value '2147483648'. The string '2147483648' is not a valid 'Int32' value.");

            element.Text = "-1";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to 0.");
        }

        /// <summary>
        /// A test for Validate(element) - validating UInt32 attribute.
        /// </summary>
        [Test]
        public async Task UInt32AttributeValidationTest()
        {
            // <xsd:simpleType name="ST_BubbleScale">
            //  <xsd:restriction base="xsd:unsignedInt">
            //    <xsd:minInclusive value="0" />
            //    <xsd:maxInclusive value="300" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_BubbleScale">
            //  <xsd:attribute name="val" type="ST_BubbleScale" default="100">
            // </xsd:complexType>
            var element = new DocumentFormat.OpenXml.Drawing.Charts.BubbleScale();

            // ***** good case ******
            element.Val = 0;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 100;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 300;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val = new UInt32Value();
            element.Val.InnerText = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value 'abc'. The string 'abc' is not a valid 'UInt32' value.");

            element.Val = 300 + 1;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxInclusive constraint failed. The value must be less than or equal to 300.");

            element.Val = 300 * 2;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxInclusive constraint failed. The value must be less than or equal to 300.");
        }

        /// <summary>
        /// A test for Validate(element) - validating int attribute.
        /// </summary>
        [Test]
        public async Task Int32AttributeValidationTest2()
        {
            // <xsd:simpleType name="ST_Coordinate32">
            //  <xsd:restriction base="xsd:int" />
            // </xsd:simpleType>

            // <xsd:simpleType name="ST_PositiveCoordinate32">
            //  <xsd:restriction base="ST_Coordinate32">
            //    <xsd:minInclusive value="0" />
            //  </xsd:restriction>
            // </xsd:simpleType>

            // <xsd:simpleType name="ST_SlideSizeCoordinate">
            //  <xsd:restriction base="a:ST_PositiveCoordinate32">
            //    <xsd:minInclusive value="914400" />
            //    <xsd:maxInclusive value="51206400" />
            //  </xsd:restriction>
            // </xsd:simpleType>

            // <xsd:complexType name="CT_SlideSize">
            //  <xsd:attribute name="cx" type="ST_SlideSizeCoordinate" use="required">
            //  <xsd:attribute name="cy" type="ST_SlideSizeCoordinate" use="required">
            //  <xsd:attribute name="type" type="ST_SlideSizeType" use="optional" default="custom">
            // </xsd:complexType>
            var element = new DocumentFormat.OpenXml.Presentation.SlideSize();
            element.Cy = 914400;

            // ***** good case ******
            element.Cx = 914400 + 914400;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Cx = 914400;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Cx.InnerText = "914400";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Cx.InnerText = "+914400";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Cx = 51206400;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Cx.InnerText = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'cx' has invalid value 'abc'. The string 'abc' is not a valid 'Int32' value.");

            // Int64 overflow
            element.Cx.InnerText = "9223372036854775808";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'cx' has invalid value '9223372036854775808'. The string '9223372036854775808' is not a valid 'Int32' value.");

            // INt64 overflow
            element.Cx.InnerText = "-9223372036854775808";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'cx' has invalid value '-9223372036854775808'. The string '-9223372036854775808' is not a valid 'Int32' value.");

            element.Cx = -1;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to 914400.");

            element.Cx = 914400 - 1;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to 914400.");

            element.Cx = 51206400 + 1;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxInclusive constraint failed. The value must be less than or equal to 51206400.");
        }

        /// <summary>
        /// A test for Validate(element) - validating long attribute.
        /// </summary>
        [Test]
        public async Task Int64AttributeValidationTest()
        {
            // <xs:simpleType name="ST_Coordinate">
            //   <xs:restriction base="xsd:long">
            //     <xs:minInclusive value="-27273042329600" />
            //     <xs:maxInclusive value="27273042316900" />
            //   </xs:restriction>
            // </xs:simpleType>

            // <xs:simpleType name="ST_PositiveCoordinate">
            //   <xs:annotation>
            //     <xs:documentation>Positive Coordinate</xs:documentation>
            //   </xs:annotation>
            //   <xs:restriction base="xsd:long">
            //     <xs:minInclusive value="0" />
            //     <xs:maxInclusive value="2147483647" />
            //   </xs:restriction>
            // </xs:simpleType>

            // <xs:complexType name="CT_Point2D">
            //   <xs:attribute name="x" type="ST_Coordinate" use="required">
            //   <xs:attribute name="y" type="ST_Coordinate" use="required">
            // </xs:complexType>

            // <xs:complexType name="CT_PositiveSize2D">
            //   <xs:attribute name="cx" type="ST_PositiveCoordinate" use="required">
            //   <xs:attribute name="cy" type="ST_PositiveCoordinate" use="required">
            // </xs:complexType>
            var element = new DocumentFormat.OpenXml.Drawing.ChildExtents();
            element.Cy = 914400;

            // ***** good case ******
            element.Cx = 914400 + 914400;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Cx = 914400;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Cx.InnerText = "914400";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Cx.InnerText = "+914400";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Cx = 51206400;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Cx.InnerText = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'cx' has invalid value 'abc'. The string 'abc' is not a valid 'Int64' value.");

            // Int64 overflow
            element.Cx.InnerText = "9223372036854775808";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'cx' has invalid value '9223372036854775808'. The string '9223372036854775808' is not a valid 'Int64' value.");

            // INt64 overflow
            element.Cx.InnerText = "-9223372036854775809";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'cx' has invalid value '-9223372036854775809'. The string '-9223372036854775809' is not a valid 'Int64' value.");

            element.Cx = -2147483647L;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to 0.");

            element.Cx = 0 - 1;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to 0.");

            element.Cx = 2147483647L + 1;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxInclusive constraint failed. The value must be less than or equal to 2147483647.");
        }

        /// <summary>
        /// A test for Validate(element) - validating unsignedLong value.
        /// </summary>
        [Test]
        public async Task UInt64ValueValidationTest()
        {
            // only one in element
            var element = new DocumentFormat.OpenXml.VariantTypes.VTUnsignedInt64();

            // ***** good case ******
            element.Text = "20";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = ulong.MinValue.ToString();
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = uint.MaxValue.ToString();
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = ulong.MaxValue.ToString();
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Text = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The element 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes:ui8' has invalid value 'abc'. The string 'abc' is not a valid 'UInt64' value.");

            // UInt64 overflow
            element.Text = "18446744073709551616";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The element 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes:ui8' has invalid value '18446744073709551616'. The string '18446744073709551616' is not a valid 'UInt64' value.");

            // UInt64 overflow
            element.Text = "-1";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The element 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes:ui8' has invalid value '-1'. The string '-1' is not a valid 'UInt64' value.");

            // unsigned int64 can not have "+"
            element.Text = "+20";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The element 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes:ui8' has invalid value '+20'. The string '+20' is not a valid 'UInt64' value.");
        }

        /// <summary>
        /// A test for Validate(element) - validating float attribute.
        /// </summary>
        [Test]
        public async Task FloatAttributeValidationTest()
        {
            // <xsd:complexType name="CT_TLAnimVariantFloatVal">
            //  <xsd:attribute name="val" type="xsd:float" use="required">
            // </xsd:complexType>
            var element = new DocumentFormat.OpenXml.Presentation.FloatVariantValue();

            // ***** good case ******
            element.Val = float.MinValue;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 10000.001F;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 10.23e4F;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = float.MaxValue;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = float.Epsilon;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = float.NegativeInfinity;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = float.PositiveInfinity;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // NaN (not a number)
            element.Val = float.NaN;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val.InnerText = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value 'abc'. The string 'abc' is not a valid 'Single' value.");

#if NETFRAMEWORK // Fails due to https://github.com/dotnet/coreclr/issues/27898
            // float overflow
            element.Val.InnerText = "-3.402823e39";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value '-3.402823e39'. The string '-3.402823e39' is not a valid 'Single' value.");

            // float overflow
            element.Val.InnerText = "3.402823e39";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value '3.402823e39'. The string '3.402823e39' is not a valid 'Single' value.");
#endif
        }

        /// <summary>
        /// A test for Validate(element) - validating double attribute.
        /// </summary>
        [Test]
        public async Task DoubleAttributeValidationTest()
        {
            // <xsd:simpleType name="ST_AxisUnit">
            //  <xsd:restriction base="xsd:double">
            //    <xsd:minExclusive value="0" />
            //  </xsd:restriction>
            // </xsd:simpleType>

            // <xsd:complexType name="CT_AxisUnit">
            //  <xsd:attribute name="val" type="ST_AxisUnit" use="required">
            // </xsd:complexType>
            var element = new DocumentFormat.OpenXml.Drawing.Charts.MajorUnit();

            // ***** good case ******
            element.Val = 10000.001;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 10.23e4;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = double.MaxValue;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = double.Epsilon;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = double.PositiveInfinity;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val.InnerText = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value 'abc'. The string 'abc' is not a valid 'Double' value.");

#if NETFRAMEWORK // Fails due to https://github.com/dotnet/coreclr/issues/27898
            // double overflow
            element.Val.InnerText = "-1.79769313486232e309";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value '-1.79769313486232e309'. The string '-1.79769313486232e309' is not a valid 'Double' value.");

            // double overflow
            element.Val.InnerText = "1.79769313486232e309";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value '1.79769313486232e309'. The string '1.79769313486232e309' is not a valid 'Double' value.");
#endif

            element.Val = 0;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinExclusive constraint failed. The value must be greater than 0.");

            element.Val = 0 - double.Epsilon;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinExclusive constraint failed. The value must be greater than 0.");

            element.Val = double.NegativeInfinity;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinExclusive constraint failed. The value must be greater than 0.");

            // NaN (not a number)
            element.Val = double.NaN;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinExclusive constraint failed. The value must be greater than 0.");

            // <xsd:simpleType name="ST_LogBase">
            //  <xsd:restriction base="xsd:double">
            //    <xsd:minInclusive value="2" />
            //    <xsd:maxInclusive value="1000" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_LogBase">
            //  <xsd:attribute name="val" type="ST_LogBase" use="required">
            // </xsd:complexType>
            var logBase = new DocumentFormat.OpenXml.Drawing.Charts.LogBase();

            // ***** good case ******
            logBase.Val = 2.0;
            actual = O12Validator.Validate(logBase);
            await Assert.That(actual).IsEmpty();

            logBase.Val = 200;
            actual = O12Validator.Validate(logBase);
            await Assert.That(actual).IsEmpty();

            logBase.Val = 1000.0;
            actual = O12Validator.Validate(logBase);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            logBase.Val.InnerText = "abc";
            actual = O12Validator.Validate(logBase);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'val' has invalid value 'abc'. The string 'abc' is not a valid 'Double' value.");

            logBase.Val = -1;
            actual = O12Validator.Validate(logBase);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to 2.");

            // ******************** double.Epsilon is too small so ((double)2.0) - double.Epsilon == 2.0
            logBase.Val = 2.0 - 0.1;
            actual = O12Validator.Validate(logBase);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to 2.");

            logBase.Val = 1000.0 + 0.1;
            actual = O12Validator.Validate(logBase);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxInclusive constraint failed. The value must be less than or equal to 1000.");
        }

        /// <summary>
        /// A test for Validate(element) - validating decimal attribute.
        /// </summary>
        [Test]
        public async Task DecimalAttributeValidationTest()
        {
            // <xsd:complexType name="CT_Arc">
            //  <xsd:sequence>
            //    <xsd:group ref="EG_ShapeElements" minOccurs="0" maxOccurs="unbounded" />
            //  </xsd:sequence>
            //  <xsd:attributeGroup ref="AG_AllCoreAttributes" />
            //  <xsd:attributeGroup ref="AG_AllShapeAttributes" />
            //  <xsd:attribute name="startAngle" type="xsd:decimal" use="optional">
            //  <xsd:attribute name="endAngle" type="xsd:decimal" use="optional">
            // </xsd:complexType>
            var element = new DocumentFormat.OpenXml.Vml.Arc();

            // ***** good case ******
            element.StartAngle = decimal.MaxValue;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.StartAngle = 100000.002M;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.StartAngle.InnerText = "+100000.002";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.StartAngle.InnerText = "-100000.002";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.StartAngle = decimal.MinusOne;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.StartAngle = decimal.MinValue;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.StartAngle = decimal.One;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.StartAngle = decimal.Zero;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.StartAngle.InnerText = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'startangle' has invalid value 'abc'. The string 'abc' is not a valid 'Decimal' value.");

            // decimal overflow
            element.StartAngle.InnerText = "-79228162514264337593543950336";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'startangle' has invalid value '-79228162514264337593543950336'. The string '-79228162514264337593543950336' is not a valid 'Decimal' value.");

            // decimal overflow
            element.StartAngle.InnerText = "79228162514264337593543950336";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'startangle' has invalid value '79228162514264337593543950336'. The string '79228162514264337593543950336' is not a valid 'Decimal' value.");
        }

        /// <summary>
        /// A test for Validate(element) - validating integer attribute.
        /// </summary>
        [Test]
        public async Task IntegerAttributeValidationTest()
        {
            // <xsd:simpleType name="ST_Integer2">
            //  <xsd:restriction base="xsd:integer">
            //    <xsd:minInclusive value="-2" />
            //    <xsd:maxInclusive value="2" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_Integer2">
            //  <xsd:attribute name="val" type="ST_Integer2" use="required">
            // </xsd:complexType>
            var element = new DocumentFormat.OpenXml.Math.ArgumentSize();

            // ***** good case ******
            element.Val = -2;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 2;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = 0;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val.InnerText = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/officeDocument/2006/math:val' has invalid value 'abc'. The string 'abc' is not a valid 'http://www.w3.org/2001/XMLSchema:integer' value.");

            element.Val = -3;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MinInclusive constraint failed. The value must be greater than or equal to -2.");

            element.Val = 3;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The MaxInclusive constraint failed. The value must be less than or equal to 2.");
        }

        /// <summary>
        /// A test for Validate(element) - validating nonNegativeInteger attribute.
        /// </summary>
        [Test]
        public async Task NonNegativeIntegerValueValidationTest()
        {
            // <xsd:element name="ScriptLanguage" type="xsd:nonNegativeInteger">
            var element = new DocumentFormat.OpenXml.Vml.Spreadsheet.ScriptLanguage();

            // ***** good case ******
            element.Text = "20";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = "+20";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = "0";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = "-0";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = uint.MaxValue.ToString();
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Text = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The element 'urn:schemas-microsoft-com:office:excel:ScriptLanguage' has invalid value 'abc'. The string 'abc' is not a valid 'http://www.w3.org/2001/XMLSchema:nonNegativeInteger' value.");

            // negative integer is error.
            element.Text = "-1";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The element 'urn:schemas-microsoft-com:office:excel:ScriptLanguage' has invalid value '-1'. The string '-1' is not a valid 'http://www.w3.org/2001/XMLSchema:nonNegativeInteger' value.");
        }

        /// <summary>
        /// A test for Validate(element) - validating positiveInteger attribute.
        /// </summary>
        [Test]
        public async Task PositiveIntegerAttributeValidationTest()
        {
            // In vml-wordprocessingDrawing
            // <xsd:complexType name="CT_Border">
            //  <xsd:attribute name="type" type="ST_BorderType" use="optional">
            //  <xsd:attribute name="width" type="xsd:positiveInteger" use="optional">
            //  <xsd:attribute name="shadow" type="ST_BorderShadow" use="optional">
            // </xsd:complexType>
            var element = new DocumentFormat.OpenXml.Vml.Wordprocessing.TopBorder();

            // ***** good case ******
            element.Width = 1;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Width = 2;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Width = 1000;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Width.InnerText = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'width' has invalid value 'abc'. The string 'abc' is not a valid 'http://www.w3.org/2001/XMLSchema:positiveInteger' value.");

            element.Width = 0;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'width' has invalid value '0'. The string '0' is not a valid 'http://www.w3.org/2001/XMLSchema:positiveInteger' value.");

            element.Width = -3;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'width' has invalid value '-3'. The string '-3' is not a valid 'http://www.w3.org/2001/XMLSchema:positiveInteger' value.");
        }

        /// <summary>
        /// A test for Validate(element) - validating dateTime attribute.
        /// </summary>
        [Test]
        public async Task DateTimeAttributeValidationTest()
        {
            // <xsd:simpleType name="ST_DateTime">
            //  <xsd:annotation>
            //    <xsd:documentation>Standard Date and Time Storage Format</xsd:documentation>
            //  </xsd:annotation>
            //  <xsd:restriction base="xsd:dateTime" />
            // </xsd:simpleType>
            var element = new DocumentFormat.OpenXml.Wordprocessing.SdtContentDate();

            // ***** good case ******
            element.FullDate = DateTime.MinValue;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.FullDate = DateTime.MaxValue;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.FullDate = DateTime.Now;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.FullDate = DateTime.Today;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.FullDate = DateTime.UtcNow;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.FullDate.InnerText = XmlConvert.ToString(DateTime.Now, XmlDateTimeSerializationMode.Local);
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.FullDate.InnerText = XmlConvert.ToString(DateTime.Today, XmlDateTimeSerializationMode.RoundtripKind);
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.FullDate.InnerText = XmlConvert.ToString(DateTime.UtcNow, XmlDateTimeSerializationMode.Utc);
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.FullDate.InnerText = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:fullDate' has invalid value 'abc'. The string 'abc' is not a valid 'DateTime' value.");

            element.FullDate.InnerText = "123";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:fullDate' has invalid value '123'. The string '123' is not a valid 'DateTime' value.");
        }

        /// <summary>
        /// A test for Validate(element) - validating enum attribute.
        /// </summary>
        [Test]
        public async Task EnumAttributeValidationTest()
        {
            // <xsd:simpleType name="ST_FontFamily">
            //   <xsd:restriction base="xsd:string">
            //     <xsd:enumeration value="decorative">
            //     <xsd:enumeration value="modern">
            //     <xsd:enumeration value="roman">
            //     <xsd:enumeration value="script">
            //     <xsd:enumeration value="swiss">
            //     <xsd:enumeration value="auto">
            //   </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_FontFamily">
            //   <xsd:attribute name="val" type="ST_FontFamily" use="required">
            // </xsd:complexType>
            var element = new FontFamily();

            // ***** good case ******
            element.Val = FontFamilyValues.Auto;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = FontFamilyValues.Decorative;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = FontFamilyValues.Modern;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = FontFamilyValues.Roman;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = FontFamilyValues.Script;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = FontFamilyValues.Swiss;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val.InnerText = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:family[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");

            element.Val.InnerText = "Noo";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:family[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");

            // Invalid character case.
            element.Val.InnerText = "Auto";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:family[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");
        }

        /// <summary>
        /// A test for Validate(element) - validating enum value.
        /// </summary>
        [Test]
        public async Task EnumValueValidationTest()
        {
            // <xsd:simpleType name="ST_SourceType">
            //  <xsd:restriction base="ST_String255">
            //    <xsd:enumeration value="ArticleInAPeriodical">
            //    <xsd:enumeration value="Book">
            //    <xsd:enumeration value="BookSection">
            //    <xsd:enumeration value="JournalArticle">
            //    <xsd:enumeration value="ConferenceProceedings">
            //    <xsd:enumeration value="Report">
            //    <xsd:enumeration value="SoundRecording">
            //    <xsd:enumeration value="Performance">
            //    <xsd:enumeration value="Art">
            //    <xsd:enumeration value="DocumentFromInternetSite">
            //    <xsd:enumeration value="InternetSite">
            //    <xsd:enumeration value="Film">
            //    <xsd:enumeration value="Interview">
            //    <xsd:enumeration value="Patent">
            //    <xsd:enumeration value="ElectronicSource">
            //    <xsd:enumeration value="Case">
            //    <xsd:enumeration value="Misc">
            //  </xsd:restriction>
            // </xsd:simpleType>
            var element = new DocumentFormat.OpenXml.Bibliography.SourceType();

            // ***** good case ******
            element.Text = "ArticleInAPeriodical";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = "Art";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = "Interview";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = "Misc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Text = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");

            element.Text = "abc";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");
        }

        /// <summary>
        /// A test for Validate(element) - validating string attribute.
        /// </summary>
        [Test]
        public async Task StringAttributeValidationTest()
        {
            // <xsd:simpleType name="ST_Cnf">
            //  <xsd:restriction base="xsd:string">
            //    <xsd:length value="12" />
            //    <xsd:pattern value="[01]*" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_Cnf">
            //  <xsd:attribute name="val" type="ST_Cnf" use="required">
            // </xsd:complexType>
            var element = new ConditionalFormatStyle();

            // string length

            // ***** good case ******
            element.Val = "010101010101";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val = null;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_MissRequiredAttribute");

            element.Val = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The attribute value cannot be empty.");

            element.Val.InnerText = "0101";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The actual length according to data type 'string' is not equal to the specified length. The expected length is 12.");

            element.Val = "0101010101010";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The actual length according to data type 'string' is not equal to the specified length. The expected length is 12.");

            // pattern invalid
            element.Val = "010101010102";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The Pattern constraint failed. The expected pattern is [01]*.");

            // pattern invalid
            element.Val = "invalid";
            actual = O12Validator.Validate(element);

            var items = actual.OrderBy(e => e.Description, StringComparer.Ordinal).ToList();
            await Assert.That(items).Count().IsEqualTo(2);
            await Assert.That(items[0].Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value 'invalid'. The Pattern constraint failed. The expected pattern is [01]*.");
            await Assert.That(items[0].Path.XPath).IsEqualTo("/w:cnfStyle[1]");
            await Assert.That(items[0].Node).IsSameReferenceAs(element);
            await Assert.That(items[1].Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value 'invalid'. The actual length according to data type 'string' is not equal to the specified length. The expected length is 12.");
            await Assert.That(items[1].Path.XPath).IsEqualTo("/w:cnfStyle[1]");
            await Assert.That(items[1].Node).IsSameReferenceAs(element);

            // minLength. maxLength
            // <xsd:simpleType name="ST_String255">
            //  <xsd:restriction base="xsd:string">
            //    <xsd:minLength value="0" />
            //    <xsd:maxLength value="255" />
            //  </xsd:restriction>
            // </xsd:simpleType>

            // <xsd:complexType name="CT_Sources">
            //   <xsd:sequence>
            //     <xsd:element name="Source" type="CT_SourceType" minOccurs="0" maxOccurs="unbounded">
            //   </xsd:sequence>
            //   <xsd:attribute name="SelectedStyle" type="ST_String255">
            //   <xsd:attribute name="StyleName" type="ST_String255">
            //   <xsd:attribute name="URI" type="ST_String255">
            // </xsd:complexType>

            // ***** good case ******
            var sources = new Sources();
            sources.StyleName = string.Empty;
            actual = O12Validator.Validate(sources);
            await Assert.That(actual).IsEmpty();

            sources.StyleName = "Style1";
            actual = O12Validator.Validate(sources);
            await Assert.That(actual).IsEmpty();

            sources.StyleName = "1234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890" +
                                "1234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890" +
                                "1234567890123456789012345678901234567890123456789012345";
            actual = O12Validator.Validate(sources);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            sources.StyleName = "1234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890" +
                                "1234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890" +
                                "12345678901234567890123456789012345678901234567890123456";
            actual = O12Validator.Validate(sources);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The actual length according to data type 'string' is greater than the MaxLength value. The length must be smaller than or equal to 255.");
        }

        /// <summary>
        /// A test for Validate(element) - validating string pattern on attribute.
        /// </summary>
        [Test]
        public async Task StringPatternAttributeValidationTest()
        {
            // <xsd:simpleType name="ST_Cy">
            //  <xsd:annotation>
            //    <xsd:documentation>Currency Simple Type</xsd:documentation>
            //  </xsd:annotation>
            //  <xsd:restriction base="xsd:string">
            //    <xsd:pattern value="\s*[0-9]*\.[0-9]{4}\s*" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            var element = new DocumentFormat.OpenXml.VariantTypes.VTCurrency();

            // ***** good case ******
            element.Text = ".1234";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = ".1234 ";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = " .1234";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = "456.1234";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Text = "    0.1234    ";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******

            // pattern invalid
            element.Text = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");

            element.Text = "12";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The Pattern constraint failed. The expected pattern is \\s*[0-9]*\\.[0-9]{4}\\s*.");

            element.Text = "12.345";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The Pattern constraint failed. The expected pattern is \\s*[0-9]*\\.[0-9]{4}\\s*.");

            element.Text = "12.34567";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The Pattern constraint failed. The expected pattern is \\s*[0-9]*\\.[0-9]{4}\\s*.");

            element.Text = "12. 345";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The Pattern constraint failed. The expected pattern is \\s*[0-9]*\\.[0-9]{4}\\s*.");

            element.Text = "1 2.345";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The Pattern constraint failed. The expected pattern is \\s*[0-9]*\\.[0-9]{4}\\s*.");

            element.Text = "ABCD";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_ElementValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The Pattern constraint failed. The expected pattern is \\s*[0-9]*\\.[0-9]{4}\\s*.");
        }

        /// <summary>
        /// A test for Validate(element) - validating NCName attribute.
        /// </summary>
        [Test]
        public async Task NcnameAttributeValidationTest()
        {
            // in EcmaD wml.xsd

            // <xsd:complexType name="CT_CustomXmlRun">
            //  <xsd:sequence>
            //    <xsd:element name="customXmlPr" type="CT_CustomXmlPr" minOccurs="0" maxOccurs="1"></xsd:element>
            //    <xsd:group ref="EG_PContent" minOccurs="0" maxOccurs="unbounded" />
            //  </xsd:sequence>
            //  <xsd:attribute name="uri" type="ST_CustomXmlURI"></xsd:attribute>
            //  <xsd:attribute name="element" type="ST_NcName255" use="required"></xsd:attribute>
            // </xsd:complexType>

            // ***** good case ******
            var element = new CustomXmlRun();
            element.Element = "a";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Element = "_b";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Element = "_b-a";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Element = "a:b";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:element' has invalid value 'a:b'. The string 'a:b' is not a valid 'http://www.w3.org/2001/XMLSchema:NCName' value.");

            var strBuilder = new System.Text.StringBuilder(256);
            for (var i = 0; i < 256; i++)
            {
                strBuilder.Append('A');
            }

            element.Element = strBuilder.ToString();
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith("The actual length according to data type 'NCName' is greater than the MaxLength value. The length must be smaller than or equal to 255.");
        }

        /// <summary>
        /// A test for Validate(element) - validating token attribute.
        /// </summary>
        [Test]
        public async Task TokenAttributeValidationTest()
        {
            // <xsd:simpleType name="ST_Guid">
            //  <xsd:restriction base="xsd:token">
            //    <xsd:pattern value="\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_Guid">
            //  <xsd:attribute name="val" type="ST_Guid">
            // </xsd:complexType>

            // ***** good case ******
            var element = new DocPartId();
            element.Val = "{6A9B8B6F-5BD2-4BC8-9F70-7020E1357FB2}";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The Pattern constraint failed. The expected pattern is \\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\\}.");

            // should have no internal sequences of two or more spaces
            element.Val = "{6A9B8B6F-    -4BC8-9F70-7020E1357FB2}";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value '{6A9B8B6F-    -4BC8-9F70-7020E1357FB2}'. The string '{6A9B8B6F-    -4BC8-9F70-7020E1357FB2}' is not a valid 'http://www.w3.org/2001/XMLSchema:token' value.");

            // should have no leading or trailing spaces (#x20)
            element.Val = " 6A9B8B6F-5BD2-4BC8-9F70-7020E1357FB2}";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value ' 6A9B8B6F-5BD2-4BC8-9F70-7020E1357FB2}'. The string ' 6A9B8B6F-5BD2-4BC8-9F70-7020E1357FB2}' is not a valid 'http://www.w3.org/2001/XMLSchema:token' value.");

            // should not contain the carriage return (#xD), line feed (#xA) nor tab (#x9) characters
            element.Val = "{6A9B8B6F-5BD\x9-4BC8-9F70-7020E1357FB2}";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value '{6A9B8B6F-5BD\x9-4BC8-9F70-7020E1357FB2}'. The string '{6A9B8B6F-5BD\x9-4BC8-9F70-7020E1357FB2}' is not a valid 'http://www.w3.org/2001/XMLSchema:token' value.");

            // pattern invalid
            element.Val.InnerText = "1234";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The Pattern constraint failed. The expected pattern is \\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\\}.");

            element.Val = "{*A9B8B6F-5BD2-4BC8-9F70-7020E1357FB2}";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The Pattern constraint failed. The expected pattern is \\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\\}.");
        }

        /// <summary>
        /// A test for Validate(element) - validating hexBinary attribute.
        /// </summary>
        [Test]
        public async Task HexBinaryAttributeValidationTest()
        {
            // <xsd:simpleType name="ST_Panose">
            //  <xsd:restriction base="xsd:hexBinary">
            //    <xsd:length value="10" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_Panose">
            //  <xsd:attribute name="val" type="ST_Panose" use="required">
            // </xsd:complexType>

            // ***** good case ******
            var element = new Panose1Number();
            element.Val = "1234567890ABCDEFabcd";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = "ABCDEFabcdef12345678";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The attribute value cannot be empty.");

            element.Val.InnerText = "1234";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The actual length according to data type 'hexBinary' is not equal to the specified length. The expected length is 10.");

            // hexBinary must contain an even number of characters. See bug #648390
            element.Val = "ABCDEFabcdef123456789";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value 'ABCDEFabcdef123456789'. The string 'ABCDEFabcdef123456789' is not a valid 'http://www.w3.org/2001/XMLSchema:hexBinary' value.");

            // too long
            element.Val = "ABCDEFabcdef1234567890";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The actual length according to data type 'hexBinary' is not equal to the specified length. The expected length is 10.");

            // invalid 'X'
            element.Val.InnerText = "ABCDEFabcdef1234567X";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value 'ABCDEFabcdef1234567X'. The string 'ABCDEFabcdef1234567X' is not a valid 'http://www.w3.org/2001/XMLSchema:hexBinary' value.");

            // invalid 'X'
            element.Val.InnerText = "ABCDEFabcdefX1234567";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value 'ABCDEFabcdefX1234567'. The string 'ABCDEFabcdefX1234567' is not a valid 'http://www.w3.org/2001/XMLSchema:hexBinary' value.");
        }

        /// <summary>
        /// A test for Validate(element) - validating base64Binary attribute.
        /// </summary>
        [Test]
        public async Task Base64BinaryAttributeValidationTest()
        {
            // ***** good case ******
            var element = new DocumentProtection();
            element.Hash = string.Empty;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Hash = "fUmpYmCMpTxTA4pfvlhKSAgB848=";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Hash = "R3k/CLjN768ujxMXkKZOuw==";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            //// ***** error case ******
            element.Hash = "0";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:hash' has invalid value '0'. The string '0' is not a valid 'http://www.w3.org/2001/XMLSchema:base64Binary' value.");

            element.Hash = "R3k/CLjN768ujxMXkKZOuw==$";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:hash' has invalid value 'R3k/CLjN768ujxMXkKZOuw==$'. The string 'R3k/CLjN768ujxMXkKZOuw==$' is not a valid 'http://www.w3.org/2001/XMLSchema:base64Binary' value.");

            element.Hash = "*R3k/fUmpYmCMpTxTA4pfvlhKSAgB848=";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:hash' has invalid value '*R3k/fUmpYmCMpTxTA4pfvlhKSAgB848='. The string '*R3k/fUmpYmCMpTxTA4pfvlhKSAgB848=' is not a valid 'http://www.w3.org/2001/XMLSchema:base64Binary' value.");
        }

        /// <summary>
        /// A test for Validate(element) - validating base64Binary value.
        /// </summary>
        [Test]
        public async Task Base64BinaryAttributeValidationTest2()
        {
            // ***** good case ******
            var element = new UniqueTag();
            element.Val = string.Empty;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = "fUmpYmCMpTxTA4pfvlhKSAgB848=";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = "R3k/CLjN768ujxMXkKZOuw==";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            //// ***** error case ******
            element.Val = "0";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value '0'. The string '0' is not a valid 'http://www.w3.org/2001/XMLSchema:base64Binary' value.");

            element.Val = "R3k/CLjN768ujxMXkKZOuw==$";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value 'R3k/CLjN768ujxMXkKZOuw==$'. The string 'R3k/CLjN768ujxMXkKZOuw==$' is not a valid 'http://www.w3.org/2001/XMLSchema:base64Binary' value.");

            element.Val = "*R3k/fUmpYmCMpTxTA4pfvlhKSAgB848=";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value '*R3k/fUmpYmCMpTxTA4pfvlhKSAgB848='. The string '*R3k/fUmpYmCMpTxTA4pfvlhKSAgB848=' is not a valid 'http://www.w3.org/2001/XMLSchema:base64Binary' value.");
        }

        /// <summary>
        /// A test for Validate(element) - validating anyURI attribute.
        /// </summary>
        [Test]
        public async Task AnyUriAttributeValidationTest()
        {
            // <xsd:complexType name="CT_Category">
            //  <xsd:attribute name="type" type="xsd:anyURI" use="required">
            //  <xsd:attribute name="pri" type="xsd:unsignedInt" use="required">
            // </xsd:complexType>

            // ***** good case ******
            var element = new DocumentFormat.OpenXml.Drawing.Diagrams.Category();
            element.Priority = 1;

            element.Type = string.Empty;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Type = "http://temp";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Type = "http://microsoft.com";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Type = "http://a/b/c/d;p?q";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Type = "http://a/b/c/g;x?y#s";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Type = "<>";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Type = "http://a/../../g";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Type = "urn:schemas-microsoft-com:office:office";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Type = "http://temp##s";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'type' has invalid value 'http://temp##s'. The string 'http://temp##s' is not a valid 'Uri' value.");

            element.Type = "http:///temp";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'type' has invalid value 'http:///temp'. The string 'http:///temp' is not a valid 'Uri' value.");
        }

        /// <summary>
        /// A test for Validate(element) - validating ID attribute.
        /// </summary>
        [Test]
        public async Task IdStringAttributeValidationTest()
        {
            // In customUI.xsd

            // <xsd:simpleType name="ST_UniqueID">
            //  <xsd:restriction base="xsd:ID">
            //    <xsd:minLength value="1" />
            //    <xsd:maxLength value="1024" />
            //  </xsd:restriction>
            // </xsd:simpleType>

            // <xsd:complexType name="CT_Item">
            //  <xsd:attribute name="id" type="ST_UniqueID" use="optional"></xsd:attribute>
            //  <xsd:attribute name="label" type="ST_String" use="optional"></xsd:attribute>
            //  <xsd:attribute name="image" type="ST_Uri" use="optional"></xsd:attribute>
            //  <xsd:attribute name="imageMso" type="ST_ID" use="optional"></xsd:attribute>
            //  <xsd:attribute name="screentip" type="ST_String" use="optional"></xsd:attribute>
            //  <xsd:attribute name="supertip" type="ST_String" use="optional"></xsd:attribute>
            // </xsd:complexType>

            // ***** good case ******
            var element = new DocumentFormat.OpenXml.Office.CustomUI.Item();

            element.Id = "A";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Id = "\x4E00";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Id = "A1";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Id = "_";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Id = "ABCD";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Id = "ABCD_1234-XY.00";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Id = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'id' has invalid value ''. The attribute value cannot be empty.");

            element.Id = "1A";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'id' has invalid value '1A'. The string '1A' is not a valid 'http://www.w3.org/2001/XMLSchema:ID' value.");

            element.Id = ".B";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'id' has invalid value '.B'. The string '.B' is not a valid 'http://www.w3.org/2001/XMLSchema:ID' value.");

            element.Id = "http:///temp";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'id' has invalid value 'http:///temp'. The string 'http:///temp' is not a valid 'http://www.w3.org/2001/XMLSchema:ID' value.");
        }

        /// <summary>
        /// A test for Validate(element) - validating QName attribute.
        /// </summary>
        [Test]
        public async Task QNameAttributeValidationTest()
        {
            // In customUI.xsd

            // <xsd:simpleType name="ST_QID">
            //  <xsd:restriction base="xsd:QName">
            //    <xsd:minLength value="1" />
            //    <xsd:maxLength value="1024" />
            //  </xsd:restriction>
            // </xsd:simpleType>

            // <xsd:complexType name="CT_ControlCloneQat">
            //  <xsd:complexContent>
            //    <xsd:extension base="CT_ControlBase">
            //      <xsd:attribute name="id" type="ST_ID" use="optional"></xsd:attribute>
            //      <xsd:attribute name="idQ" type="ST_QID" use="optional"></xsd:attribute>
            //      <xsd:attributeGroup ref="AG_IDMso" />
            //      <xsd:attributeGroup ref="AG_Description" />
            //      <xsd:attributeGroup ref="AG_SizeAttributes" />
            //    </xsd:extension>
            //  </xsd:complexContent>
            // </xsd:complexType>

            // ***** good case ******
            var element = new DocumentFormat.OpenXml.Office.CustomUI.QuickAccessToolbarControlClone();
            element.AddNamespaceDeclaration("A", "http://test");

            element.IdQ = "A";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.IdQ = "A:b";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.IdQ = "A1";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.IdQ = "_";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.IdQ = "ABCD";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.IdQ = "ABCD_1234-XY.00";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.IdQ = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The attribute value cannot be empty.");

            element.IdQ = ":";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'idQ' has invalid value ':'. The string ':' is not a valid 'http://www.w3.org/2001/XMLSchema:QName' value.");

            element.IdQ = ":A";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'idQ' has invalid value ':A'. The string ':A' is not a valid 'http://www.w3.org/2001/XMLSchema:QName' value.");

            element.IdQ = "A:";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'idQ' has invalid value 'A:'. The string 'A:' is not a valid 'http://www.w3.org/2001/XMLSchema:QName' value.");

            element.IdQ = "1A";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'idQ' has invalid value '1A'. The string '1A' is not a valid 'http://www.w3.org/2001/XMLSchema:QName' value.");

            element.IdQ = ".B";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'idQ' has invalid value '.B'. The string '.B' is not a valid 'http://www.w3.org/2001/XMLSchema:QName' value.");

            element.IdQ = "http:///temp";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'idQ' has invalid value 'http:///temp'. The string 'http:///temp' is not a valid 'http://www.w3.org/2001/XMLSchema:QName' value.");
        }

        /// <summary>
        /// A test for Validate(element) - validating list attribute.
        /// </summary>
        [Test]
        public async Task ListAttributeValidationTest()
        {
            // ST_AxisType is enum

            // <xsd:simpleType name="ST_AxisTypes">
            //  <xsd:annotation>
            //    <xsd:documentation>Axis Type List</xsd:documentation>
            //  </xsd:annotation>
            //  <xsd:list itemType="ST_AxisType" />
            // </xsd:simpleType>
            var element = new DocumentFormat.OpenXml.Drawing.Diagrams.PresentationOf();

            // <xsd:simpleType name="ST_CellSpan">
            //  <xsd:restriction base="xsd:string" />
            // </xsd:simpleType>

            // <xsd:simpleType name="ST_CellSpans">
            //  <xsd:list itemType="ST_CellSpan" />
            // </xsd:simpleType>
            var row = new DocumentFormat.OpenXml.Spreadsheet.Row();

            // ***** good case ******
            row.Spans = new ListValue<StringValue>();
            row.Spans.InnerText = "a";
            var actual = O12Validator.Validate(row);
            await Assert.That(actual).IsEmpty();

            row.Spans.InnerText = "a a";
            actual = O12Validator.Validate(row);
            await Assert.That(actual).IsEmpty();

            row.Spans.InnerText = "abc";
            actual = O12Validator.Validate(row);
            await Assert.That(actual).IsEmpty();

            row.Spans.InnerText = "abc 123";
            actual = O12Validator.Validate(row);
            await Assert.That(actual).IsEmpty();

            row.Spans.InnerText = "abc a  123";
            actual = O12Validator.Validate(row);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            row.Spans.InnerText = string.Empty;
            actual = O12Validator.Validate(row);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The attribute value cannot be empty.");

            row.Spans.InnerText = " ";
            actual = O12Validator.Validate(row);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'spans' has invalid value ' '.");

            // <xsd:simpleType name="ST_Ints">
            //  <xsd:list itemType="xsd:int" />
            // </xsd:simpleType>
            // ***** good case ******
            element.Start = new ListValue<Int32Value>();
            element.Start.InnerText = "1";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Start.InnerText = "1 -2";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Start.InnerText = "123";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Start.InnerText = "+123 456";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Start.InnerText = "123 -4  56";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Start.InnerText = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).EndsWith(" The attribute value cannot be empty.");

            element.Start.InnerText = "a";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'st' has invalid value 'a'.");

            element.Start.InnerText = "a 1";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'st' has invalid value 'a 1'.");

            element.Start.InnerText = "1 a";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'st' has invalid value '1 a'.");

            element.Start.InnerText = "1 23 4a";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'st' has invalid value '1 23 4a'.");
        }

        /// <summary>
        /// A test for Validate(element) - validating union attribute.
        /// </summary>
        [Test]
        public async Task UnionAttributeValidationTest()
        {
            // <xsd:simpleType name="ST_HexColorAuto">
            //    <xsd:restriction base="xsd:string">
            //      <xsd:enumeration value="auto">
            //      </xsd:enumeration>
            //    </xsd:restriction>
            //  </xsd:simpleType>
            //  <xsd:simpleType name="ST_HexColorRGB">
            //    <xsd:restriction base="xsd:hexBinary">
            //      <xsd:length value="3" fixed="true" />
            //    </xsd:restriction>
            //  </xsd:simpleType>
            //  <xsd:simpleType name="ST_HexColor">
            //    <xsd:union memberTypes="ST_HexColorAuto ST_HexColorRGB" />
            //  </xsd:simpleType>
            //  <xsd:complexType name="CT_Color">
            //    <xsd:attribute name="val" type="ST_HexColor" use="required">
            //    <xsd:attribute name="themeColor" type="ST_ThemeColor" use="optional">
            //    <xsd:attribute name="themeTint" type="ST_UcharHexNumber" use="optional">
            //    <xsd:attribute name="themeShade" type="ST_UcharHexNumber" use="optional">
            //  </xsd:complexType>
            var element = new DocumentFormat.OpenXml.Wordprocessing.Color();
            element.Val = new StringValue();

            // ***** good case ******
            element.Val.InnerText = "auto";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "123456";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "FF12AB";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val.InnerText = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeUnionFailedEx");
            await Assert.That(actual.First().Description).EndsWith("is not valid according to any of the memberTypes of the union.");

            element.Val.InnerText = "auto1";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeUnionFailedEx");
            await Assert.That(actual.First().Description).EndsWith("is not valid according to any of the memberTypes of the union.");

            element.Val.InnerText = "1234567";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeUnionFailedEx");
            await Assert.That(actual.First().Description).EndsWith("is not valid according to any of the memberTypes of the union.");

            element.Val.InnerText = "1234";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeUnionFailedEx");
            await Assert.That(actual.First().Description).EndsWith("is not valid according to any of the memberTypes of the union.");
        }

        /// <summary>
        /// A test for Validate(element) - validating union attribute.
        /// </summary>
        [Test]
        public async Task UnionAttributeValidationTest2()
        {
            // <xsd:simpleType name="ST_NonZeroDecimalNumber">
            //  <xsd:union memberTypes="ST_UnsignedDecimalNumberMin1 ST_SignedDecimalNumberMax-1" />
            // </xsd:simpleType>
            // <xsd:complexType name="CT_NonZeroDecimalNumber">
            //  <xsd:attribute name="val" type="ST_NonZeroDecimalNumber" use="required"></xsd:attribute>
            // </xsd:complexType>
            // <xsd:simpleType name="ST_UnsignedDecimalNumberMin1">
            //  <xsd:restriction base="xsd:int">
            //    <xsd:minInclusive value="1" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:simpleType name="ST_SignedDecimalNumberMax-1">
            //  <xsd:restriction base="xsd:int">
            //    <xsd:maxInclusive value="-1" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            var element = new DocumentFormat.OpenXml.Wordprocessing.DivId();
            element.Val = new StringValue();

            // ***** good case ******
            element.Val.InnerText = "1";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = int.MaxValue.ToString();
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = int.MinValue.ToString();
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "-1";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val.InnerText = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeUnionFailedEx");
            await Assert.That(actual.First().Description).EndsWith("is not valid according to any of the memberTypes of the union.");

            element.Val.InnerText = "0";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeUnionFailedEx");
            await Assert.That(actual.First().Description).EndsWith("is not valid according to any of the memberTypes of the union.");

            element.Val.InnerText = "-0";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeUnionFailedEx");
            await Assert.That(actual.First().Description).EndsWith("is not valid according to any of the memberTypes of the union.");

            element.Val.InnerText = "ABC";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeUnionFailedEx");
            await Assert.That(actual.First().Description).EndsWith("is not valid according to any of the memberTypes of the union.");
        }

        /// <summary>
        /// A test for Validate(element) - validating ST_OnOff attribute.
        /// </summary>
        [Test]
        public async Task OnOffValueValidationTest2()
        {
            var element = new Bold();

            // ***** good case ******
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = true;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = false;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "true";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "false";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "on";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "off";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "1";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val.InnerText = "0";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.Val.InnerText = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:b[1]");
            await Assert.That(actual.First().Description).EndsWith(" The attribute value cannot be empty.");

            element.Val.InnerText = "Noo";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:b[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value 'Noo'. The Enumeration constraint failed.");

            element.Val.InnerText = "On";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:b[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value 'On'. The Enumeration constraint failed.");

            element.Val.InnerText = "False";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:b[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:val' has invalid value 'False'. The Enumeration constraint failed.");
        }

        /// <summary>
        /// A test for Validate(element) - validating ST_TrueFalseBlank attribute.
        /// This type is mapped to TrueFalseBlankValue.
        /// </summary>
        [Test]
        public async Task TrueFalseBlankValueValidationTest2()
        {
            // <xsd:simpleType name="ST_TrueFalseBlank">
            //  <xsd:annotation>
            //    <xsd:documentation>Boolean Value with Blank [False] State</xsd:documentation>
            //  </xsd:annotation>
            //  <xsd:restriction base="xsd:string">
            //    <xsd:enumeration value="t">
            //    <xsd:enumeration value="f">
            //    <xsd:enumeration value="true">
            //    <xsd:enumeration value="false">
            //    <xsd:enumeration value="">
            //      <xsd:annotation>
            //        <xsd:documentation>Blank – Logical False</xsd:documentation>
            //      </xsd:annotation>
            //    </xsd:enumeration>
            //  </xsd:restriction>
            // </xsd:simpleType>
            var element = new DocumentFormat.OpenXml.Vml.ShapeHandle();

            // ***** good case ******
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.InvertX = true;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.InvertX = false;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.InvertX.InnerText = "true";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.InvertX.InnerText = "false";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.InvertX.InnerText = "t";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.InvertX.InnerText = "f";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.InvertX.InnerText = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******
            element.InvertX.InnerText = "Noo";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/v:h[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'invx' has invalid value 'Noo'. The Enumeration constraint failed.");

            element.InvertX.InnerText = "True";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/v:h[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'invx' has invalid value 'True'. The Enumeration constraint failed.");

            element.InvertX.InnerText = "F";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/v:h[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");
            await Assert.That(actual.First().Description).IsEqualTo("The attribute 'invx' has invalid value 'F'. The Enumeration constraint failed.");
        }

        #endregion

        #region unit test with test file data

        /// <summary>
        /// A test for Validate(Stream) - validating Spreadsheet package.
        /// </summary>
        [Test]
        public async Task SpreadsheetDocumentValidatingTest()
        {
            using (var stream = GetStream(TestFiles.Basicspreadsheet))
            using (var sdoc = SpreadsheetDocument.Open(stream, false))
            {
                var o12actual = O12Validator.Validate(sdoc);
                await Assert.That(o12actual).IsEmpty();

                // Office2010
                var o14actual = O14Validator.Validate(sdoc);
                await Assert.That(o14actual).IsEmpty();
            }
        }

        /// <summary>
        /// A test for Validate(OpenXmlPackage) - validating Wordprocessing package.
        /// </summary>
        [Test]
        public async Task WordprocessingDocumentValidatingTest()
        {
            using (var stream = GetStream(TestFiles.Complex0docx))
            using (var wordTestDocument = WordprocessingDocument.Open(stream, false))
            {
                // TODO: Abstract for version
                var o12actual = O12Validator.Validate(wordTestDocument);
                await Assert.That(o12actual).HasSingleItem(); // The value 'actual' should contain one validation error for 'doNotEmbedSmartTags' in the test document.

                // Office2010
                var o14actual = O14Validator.Validate(wordTestDocument);
                await Assert.That(o14actual).HasSingleItem(); // The value 'actual' should contain one validation error for 'doNotEmbedSmartTags' in the test document.
            }
        }

        /// <summary>
        /// A test for Validate(OpenXmlPackage) - validating 2010 Wordprocessing package.
        /// </summary>
        [Test]
        public async Task Wordprocessing2010DocumentValidatingTest()
        {
            using (var stream = GetStream(TestFiles.Complex2010docx))
            {
                // use OpenXmlPackage
                using (var wordTestDocument = WordprocessingDocument.Open(stream, false))
                {
                    IEnumerable<ValidationErrorInfo> actual;
                    actual = O12Validator.Validate(wordTestDocument);

                    // There are Office2010 elements and attributes in the document, so there are should validation errors.
                    await Assert.That(actual.Count()).IsEqualTo(34); // The value 'actual' should contain 34 validation error including 'doNotEmbedSmartTags' in the test document.

                    // Office2010
                    actual = O14Validator.Validate(wordTestDocument);
                    await Assert.That(actual).HasSingleItem(); // The value 'actual' should contain one validation error for 'doNotEmbedSmartTags' in the test document.
                }
            }
        }

        /// <summary>
        /// A test for Validate(Stream) - validating Presentation package.
        /// </summary>
        [Test]
        public async Task PresentationDocumentValidatingTest()
        {
            using (var stream = GetStream(TestFiles.O09_Performance_typical_pptx))
            using (var pDoc = PresentationDocument.Open(stream, false))
            {
                // use stream
                await Assert.That(O12Validator.Validate(pDoc)).IsEmpty();
                await Assert.That(O14Validator.Validate(pDoc)).IsEmpty();
            }
        }

        /// <summary>
        /// A test for Validate(OpenXmlPart) - validating Workbook part.
        /// </summary>
        [Test]
        public async Task SpreadsheetPartValidatingTest()
        {
            using (var stream = GetStream(TestFiles.Basicspreadsheet))
            using (var testDocument = SpreadsheetDocument.Open(stream, false))
            {
                // validate the workbook part only.
                var o12actual = O12Validator.Validate(testDocument.WorkbookPart);
                await Assert.That(o12actual).IsEmpty();

                // Office2010
                var o14actual = O14Validator.Validate(testDocument.WorkbookPart);
                await Assert.That(o14actual).IsEmpty();
            }
        }

        /// <summary>
        /// A test for Validate(OpenXmlPart) - validating MainDocument part.
        /// </summary>
        [Test]
        public async Task WordprocessingPartValidatingTest()
        {
            using (var stream = GetStream(TestFiles.Complex0docx))
            using (var testDocument = WordprocessingDocument.Open(stream, false))
            {
                // validate the main document part only
                var o12actual = O12Validator.Validate(testDocument.MainDocumentPart);
                await Assert.That(o12actual).IsEmpty();

                // Office2010
                var o14actual = O14Validator.Validate(testDocument.MainDocumentPart);
                await Assert.That(o14actual).IsEmpty();
            }
        }

        /// <summary>
        /// A test for Validate(OpenXmlPart) - validating StyleDefinitionsPart and StylesWithEffectsPart.
        /// </summary>
        [Test]
        public async Task Wordprocessing2010PartValidatingTest()
        {
            using (var stream = GetStream(TestFiles.Complex2010docx))
            using (var testDocument = WordprocessingDocument.Open(stream, false))
            {
                // validate the StyleDefinitionsPart
                var o12actual = O12Validator.Validate(testDocument.MainDocumentPart.StyleDefinitionsPart);
                await Assert.That(o12actual).IsEmpty();

                // Office2010
                var o14actual = O14Validator.Validate(testDocument.MainDocumentPart.StyleDefinitionsPart);
                await Assert.That(o14actual).IsEmpty();

                // can not validate the StylesWithEffectsPart against Office2007
                // actual = O12Validator.Validate(testDocument.MainDocumentPart.StylesWithEffectsPart);
                // Assert.Equal(0, actual.Count());

                // Office2010
                var o14effectsActual = O14Validator.Validate(testDocument.MainDocumentPart.StylesWithEffectsPart);
                await Assert.That(o14effectsActual).IsEmpty();
            }
        }

        /// <summary>
        /// A test for Validate(OpenXmlPart) - validating Slide part.
        /// </summary>
        [Test]
        public async Task SlidePartValidatingTest()
        {
            using (var stream = GetStream(TestFiles.O09_Performance_typical_pptx))
            using (var testDocument = PresentationDocument.Open(stream, false))
            {
                // validate one Slide part only
                var o12actual = O12Validator.Validate(testDocument.PresentationPart.SlideParts.First());
                await Assert.That(o12actual).IsEmpty();

                // Office2010
                var o14actual = O14Validator.Validate(testDocument.PresentationPart.SlideParts.First());
                await Assert.That(o14actual).IsEmpty();
            }
        }

        /// <summary>
        /// A test for Validate(element) - Workbook element.
        /// </summary>
        [Test]
        public async Task SpreadsheetElementValidatingTest()
        {
            using (var stream = GetStream(TestFiles.Basicspreadsheet))
            using (var testDocument = SpreadsheetDocument.Open(stream, false))
            {
                // validate the workbook part only.
                var o12actual = O12Validator.Validate(testDocument.WorkbookPart.Workbook);
                await Assert.That(o12actual).IsEmpty();

                // Office2010
                var o14actual = O14Validator.Validate(testDocument.WorkbookPart.Workbook);
                await Assert.That(o14actual).IsEmpty();
            }
        }

        /// <summary>
        /// A test for Validate(element) - Document element.
        /// </summary>
        [Test]
        public async Task WordprocessingElementValidatingTest()
        {
            using (var stream = GetStream(TestFiles.Complex0docx))
            using (var testDocument = WordprocessingDocument.Open(stream, false))
            {
                // validate the main document part only
                var o12actual = O12Validator.Validate(testDocument.MainDocumentPart.Document);
                await Assert.That(o12actual).IsEmpty();

                // Office2010
                var o14actual = O14Validator.Validate(testDocument.MainDocumentPart.Document);
                await Assert.That(o14actual).IsEmpty();
            }
        }

        /// <summary>
        /// A test for Validate(element) - Slide element.
        /// </summary>
        [Test]
        public async Task SlideElementValidatingTest()
        {
            using (var stream = GetStream(TestFiles.O09_Performance_typical_pptx))
            using (var testDocument = PresentationDocument.Open(stream, false))
            {
                // validate the Slide element
                var o12actual = O12Validator.Validate(testDocument.PresentationPart.SlideParts.First().Slide);
                await Assert.That(o12actual).IsEmpty();

                // Office2010
                var o14actual = O14Validator.Validate(testDocument.PresentationPart.SlideParts.First().Slide);
                await Assert.That(o14actual).IsEmpty();
            }
        }

        /// <summary>
        /// A test for Validate(part) and Validate(element).
        /// </summary>
        [Test]
        public async Task PartValidatingTest()
        {
            using (Stream stream = new MemoryStream())
            {
                using (var testDocument = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                {
                    var mainDocPart = testDocument.AddMainDocumentPart();
                    var paragraph = new DocumentFormat.OpenXml.Wordprocessing.Paragraph(new Body());
                    var document = new Document(new Body(paragraph));

                    IEnumerable<ValidationErrorInfo> actual;

                    // validate the element
                    actual = O12Validator.Validate(paragraph);
                    await Assert.That(actual).HasSingleItem();
                    var error = actual.First();
                    await Assert.That(error.Part).IsNull();
                    await Assert.That(error.Node).IsSameReferenceAs(paragraph);

                    mainDocPart.Document = document;
                    actual = O12Validator.Validate(paragraph);
                    await Assert.That(actual).HasSingleItem();
                    error = actual.First();
                    await Assert.That(error.Part).IsSameReferenceAs(mainDocPart); // should return the part.
                    await Assert.That(error.Node).IsSameReferenceAs(paragraph);
                }
            }
        }

        /// <summary>
        /// A test for Validate package structure.
        /// </summary>
        [Test]
        public async Task PackageStructureValidatingTest()
        {
            var validator = new OpenXmlValidator();

            using (var stream = new MemoryStream())
            {
                using (var wordDoc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                {
                    var mainPart = wordDoc.AddMainDocumentPart();
                    mainPart.Document = new Document();
                    mainPart.Document.Save();

                    var commentsPart = mainPart.AddNewPart<WordprocessingCommentsPart>();
                    commentsPart.Comments = new DocumentFormat.OpenXml.Wordprocessing.Comments();
                    commentsPart.Comments.Save();

                    var commentsPart2 = mainPart.AddExtendedPart(WordprocessingCommentsPart.RelationshipTypeConstant, WordprocessingCommentsPart.ContentTypeConstant, "xml");
                    commentsPart.Comments.SaveToPart(commentsPart2);

                    mainPart.Relationships.Create(mainPart.Uri, System.IO.Packaging.TargetMode.Internal, mainPart.RelationshipType);
                }

                stream.Flush();

                using (var loadedDoc = WordprocessingDocument.Open(stream, false))
                {
                    var errors = validator.Validate(loadedDoc);
                    await Assert.That(errors.Count()).IsEqualTo(2);

                    var items = errors.ToList();
                    await Assert.That(items).Count().IsEqualTo(2);
                    await Assert.That(items[0].Part).IsSameReferenceAs(loadedDoc.MainDocumentPart);
                    await Assert.That(items[0].RelatedPart).IsSameReferenceAs(loadedDoc.MainDocumentPart);
                    await Assert.That(items[0].Id).IsEqualTo("Pkg_PartIsNotAllowed");
                    await Assert.That(items[0].Path.PartUri.ToString()).IsEqualTo("/word/document.xml");
                    await Assert.That(items[0].Description).IsEqualTo("The package/part 'MainDocumentPart{/word/document.xml}' cannot have a relationship that targets part 'MainDocumentPart{/word/document.xml}'.");
                    await Assert.That(items[1].Part).IsSameReferenceAs(loadedDoc.MainDocumentPart);
                    await Assert.That(items[1].Id).IsEqualTo("Pkg_OnlyOnePartAllowed");
                    await Assert.That(items[1].Path.PartUri.ToString()).IsEqualTo("/word/document.xml");
                    await Assert.That(items[1].Description).IsEqualTo("The package/part 'MainDocumentPart{/word/document.xml}' can only have one instance of relationship that targets part 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'.");
                }
            }

            using (var stream = new MemoryStream())
            {
                using (var pptdoc = PresentationDocument.Create(stream, PresentationDocumentType.Presentation))
                {
                    var presettationPart = pptdoc.AddPresentationPart();
                    presettationPart.Presentation = new DocumentFormat.OpenXml.Presentation.Presentation();
                    presettationPart.Presentation.Save();

                    // must have a SlideMasterPart.
                    var errors = validator.Validate(pptdoc);
                    await Assert.That(errors.Count()).IsEqualTo(2);
                    var first = errors.First();

                    await Assert.That(first.Part).IsSameReferenceAs(presettationPart);
                    await Assert.That(first.RelatedPart).IsNull();
                    await Assert.That(first.Id).IsEqualTo("Pkg_RequiredPartDoNotExist");
                    await Assert.That(first.Path.PartUri.ToString()).IsEqualTo("/ppt/presentation.xml");
                    await Assert.That(first.Description).IsEqualTo("A required part 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster' is missing.");
                }
            }
        }

        /// <summary>
        /// A test for invalid xml in part.
        /// </summary>
        [Test]
        public async Task InvalidXmlInPartValidatingTest()
        {
            using (var stream = new MemoryStream())
            {
                using (var wordDoc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                {
                    var mainPart = wordDoc.AddMainDocumentPart();
                    mainPart.Document = new Document();
                    mainPart.Document.Save();

                    var commentsPart = mainPart.AddNewPart<WordprocessingCommentsPart>();
                    var comments = new DocumentFormat.OpenXml.Wordprocessing.Comments();

                    using (var sw = new StreamWriter(commentsPart.GetStream()))
                    {
                        sw.WriteLine("<w:comments xmlns:w=\"{0}\" ><w:comment></w:comment></w:comments>", comments.NamespaceUri);
                    }

                    var validator = new OpenXmlValidator();
                    var errors = validator.Validate(commentsPart);
                    await Assert.That(errors.Count()).IsEqualTo(2);

                    commentsPart.UnloadRootElement();

                    using (var sw = new StreamWriter(commentsPart.GetStream()))
                    {
                        sw.WriteLine("<w:comments xmlns:w=\"{0}\" ><w:commentX><invalid></w:comment></w:comments>", comments.NamespaceUri);
                    }

                    errors = validator.Validate(commentsPart);
                    await Assert.That(errors).HasSingleItem();
                    await Assert.That(errors.First().Part).IsSameReferenceAs(commentsPart);
                    await Assert.That(errors.First().Id).IsEqualTo("ExceptionError");
                    await Assert.That(errors.First().Path.PartUri.ToString()).IsEqualTo("/word/comments.xml");
                }
            }
        }

        /// <summary>
        /// A test for OpenXmlValidator.MaxNumberOfErrors
        /// </summary>
        [Test]
        public async Task MaxErrorsTest()
        {
            using (var stream = GetStream(TestFiles._5Errors))
            using (var testDocument = WordprocessingDocument.Open(stream, false))
            {
                IEnumerable<ValidationErrorInfo> actual;

                // validate the main document part only
                actual = O12Validator.Validate(testDocument);
                await Assert.That(actual.Count()).IsEqualTo(5);
                actual = O12Validator.Validate(testDocument.MainDocumentPart);
                await Assert.That(actual.Count()).IsEqualTo(2);
                actual = O12Validator.Validate(testDocument.MainDocumentPart.Document);
                await Assert.That(actual.Count()).IsEqualTo(2);

                var savedMaxErrors = O12Validator.MaxNumberOfErrors;

                O12Validator.MaxNumberOfErrors = 4;
                actual = O12Validator.Validate(testDocument);
                await Assert.That(actual.Count()).IsEqualTo(4);
                actual = O12Validator.Validate(testDocument.MainDocumentPart);
                await Assert.That(actual.Count()).IsEqualTo(2);
                actual = O12Validator.Validate(testDocument.MainDocumentPart.Document);
                await Assert.That(actual.Count()).IsEqualTo(2);

                O12Validator.MaxNumberOfErrors = 3;
                actual = O12Validator.Validate(testDocument);
                await Assert.That(actual.Count()).IsEqualTo(3);
                actual = O12Validator.Validate(testDocument.MainDocumentPart);
                await Assert.That(actual.Count()).IsEqualTo(2);
                actual = O12Validator.Validate(testDocument.MainDocumentPart.Document);
                await Assert.That(actual.Count()).IsEqualTo(2);

                O12Validator.MaxNumberOfErrors = 1;
                actual = O12Validator.Validate(testDocument);
                await Assert.That(actual).HasSingleItem();
                actual = O12Validator.Validate(testDocument.MainDocumentPart);
                await Assert.That(actual).HasSingleItem();
                actual = O12Validator.Validate(testDocument.MainDocumentPart.Document);
                await Assert.That(actual).HasSingleItem();

                O12Validator.MaxNumberOfErrors = savedMaxErrors;
            }
        }

        #endregion

        #region new test regarding O14 support

        /// <summary>
        /// A test for the newly added element.
        /// </summary>
        [Test]
        public async Task DspInDiagramTest()
        {
            var element = new DocumentFormat.OpenXml.Office.Drawing.Drawing();
            element.ShapeTree = new DocumentFormat.OpenXml.Office.Drawing.ShapeTree(
                                                new DocumentFormat.OpenXml.Office.Drawing.GroupShapeNonVisualProperties(
                                                        new DocumentFormat.OpenXml.Office.Drawing.NonVisualDrawingProperties() { Id = 0, Name = string.Empty },
                                                        new DocumentFormat.OpenXml.Office.Drawing.NonVisualGroupDrawingShapeProperties()),
                                                new DocumentFormat.OpenXml.Office.Drawing.GroupShapeProperties());

            // ***** good case ******
            var actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();
        }

        /// <summary>
        /// ExpectedExceptionOnValidate1Test.
        /// </summary>
        [Test]
        public void ExpectedExceptionOnValidate1Test() => Assert.ThrowsExactly<System.InvalidOperationException>(() =>
                                                                   {
                                                                       using (var stream = new MemoryStream())
                                                                       {
                                                                           using (var wordDoc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                                                                           {
                                                                               wordDoc.AddMainDocumentPart();
                                                                               wordDoc.MainDocumentPart.AddNewPart<StylesWithEffectsPart>();

                                                                               var actual = O12Validator.Validate(wordDoc.MainDocumentPart.StylesWithEffectsPart);
                                                                           }
                                                                       }
                                                                   });

        /// <summary>
        /// ExpectedExceptionOnValidate2Test.
        /// </summary>
        [Test]
        public void ExpectedExceptionOnValidate2Test() => Assert.ThrowsExactly<System.InvalidOperationException>(() =>
                                                                   {
                                                                       var o14Element = new DocumentFormat.OpenXml.Wordprocessing.StartBorder();
                                                                       var actual = O12Validator.Validate(o14Element);
                                                                   });

        /// <summary>
        /// A test for the O14 schema constraint data.
        /// </summary>
        [Test]
        public async Task O14SchemaConstraintDataTest()
        {
            /************************
              <xs:complexType name="CT_TblBorders">
                <xs:sequence>
                  <xs:element name="top" type="CT_Border" minOccurs="0">
                  <xs:element name="left" type="CT_Border" minOccurs="0">
                  <xs:element name="start" type="CT_Border" minOccurs="0" ofapi:available="o14" />
                  <xs:element name="bottom" type="CT_Border" minOccurs="0">
                  <xs:element name="right" type="CT_Border" minOccurs="0">
                  <xs:element name="end" type="CT_Border" minOccurs="0" ofapi:available="o14" />
                  <xs:element name="insideH" type="CT_Border" minOccurs="0">
                  <xs:element name="insideV" type="CT_Border" minOccurs="0">
                </xs:sequence>
              </xs:complexType>
               *********************/

            var borders = new DocumentFormat.OpenXml.Wordprocessing.TableBorders();
            borders.TopBorder = new DocumentFormat.OpenXml.Wordprocessing.TopBorder() { Val = BorderValues.Apples };

            var actual = O12Validator.Validate(borders);
            await Assert.That(actual).IsEmpty();

            // add an O14 child
            borders.StartBorder = new StartBorder() { Val = BorderValues.ArchedScallops };
            actual = O12Validator.Validate(borders);

            // should report error in O12
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().Node).IsSameReferenceAs(borders);
            await Assert.That(actual.First().RelatedNode).IsSameReferenceAs(borders.StartBorder);
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(actual.First().Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);

            // should not report error in O14
            actual = O14Validator.Validate(borders);
            await Assert.That(actual).IsEmpty();

            borders.RightBorder = new DocumentFormat.OpenXml.Wordprocessing.RightBorder() { Val = BorderValues.BabyPacifier };

            actual = O12Validator.Validate(borders);

            // should report error in O12
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().Node).IsSameReferenceAs(borders);
            await Assert.That(actual.First().RelatedNode).IsSameReferenceAs(borders.StartBorder);
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(actual.First().Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);

            // should not report error in O14
            actual = O14Validator.Validate(borders);
            await Assert.That(actual).IsEmpty();

            borders.EndBorder = new EndBorder() { Val = BorderValues.Cabins };

            actual = O12Validator.Validate(borders);

            // should report error in O12
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().Node).IsSameReferenceAs(borders);
            await Assert.That(actual.First().RelatedNode).IsSameReferenceAs(borders.StartBorder);
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(actual.First().Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);

            // should not report error in O14
            actual = O14Validator.Validate(borders);
            await Assert.That(actual).IsEmpty();

            // remove a required attribute from the O14 element.
            borders.EndBorder.Val = null;

            // should report attribute error in O14
            actual = O14Validator.Validate(borders);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().Node).IsSameReferenceAs(borders.EndBorder);
            await Assert.That(actual.First().RelatedNode).IsNull();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_MissRequiredAttribute");
        }

        /// <summary>
        /// Test merged Enum validation.
        /// </summary>
        [Test]
        public async Task EnumValidationO14SupportTest()
        {
            var element = new DocumentFormat.OpenXml.Wordprocessing.LeftBorder();

            // ***** good case ******

            // the following values are valid in both Office2007 and Office2010.
            element.Val = BorderValues.Apples;
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = BorderValues.BabyPacifier;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = BorderValues.Cabins;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = BorderValues.DashDotStroked;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = BorderValues.Earth1;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Val = BorderValues.Fans;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******

            // following are invalid for both Office2007 and Office2010
            element.Val.InnerText = string.Empty;
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:left[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");

            actual = O14Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:left[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");

            element.Val.InnerText = "Noo";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:left[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");

            actual = O14Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:left[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");

            // Invalid character case.
            element.Val.InnerText = "Dashed"; // the correct value is "dashed"
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:left[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");

            actual = O14Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:left[1]");
            await Assert.That(actual.First().Description).EndsWith(" The Enumeration constraint failed.");

            //// assign a value which is valid in Office2010, but not in Office2007
            element.Val = BorderValues.TriangleCircle1;

            // should report error in O12 validator.
            // In M5, the enum is also available in O12
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // Assert.Equal(ValidationErrorType.Schema, actual.First().ErrorType);
            // Assert.Equal("Sch_AttributeValueDataTypeDetailed", actual.First().Id);
            // Assert.Equal("/w:left[1]", actual.First().Path.XPath);
            // Assert.True(actual.First().Description.EndsWith(" The Enumeration constraint failed."));

            // should not report error in O14 validator.
            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();
        }

        /// <summary>
        /// Test new Office2010 new added attributes validation.
        /// </summary>
        [Test]
        public async Task AttributeValidationO14SupportTest()
        {
            var element = new Indentation();

            // ***** good case ******

            // the following attributes are valid in both Office2007 and Office2010.
            element.Left = "10";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            element.Right = "20";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******

            // following are invalid for both Office2007 and Office2010
            element.SetAttribute(new OpenXmlAttribute("foo", "bar", "http://foo", "egg"));
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_UndeclaredAttribute");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:ind[1]");

            actual = O14Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_UndeclaredAttribute");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:ind[1]");
            element.RemoveAttribute("bar", "http://foo");

            // The w:start only valid in Office2010.
            element.Start = "10";

            // should report error in Office2007 validator.
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_UndeclaredAttribute");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:ind[1]");
            await Assert.That(actual.First().Description).IsEqualTo("The 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:start' attribute is not declared.");

            // should NOT report error in Office2010 validator.
            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // The w:start only valid in Office2010.
            // Also set the value to error.
            element.Start.InnerText = "Foo";

            // should report Sch_UndeclaredAttribute error in Office2007 validator.
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_UndeclaredAttribute");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:ind[1]");
            await Assert.That(actual.First().Description).IsEqualTo("The 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:start' attribute is not declared.");

            // should report Sch_AttributeUnionFailedEx error in Office2010 validator.
            actual = O14Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeUnionFailedEx");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:ind[1]");
        }

        /// <summary>
        /// Test changed value type for attribute in O14.
        /// </summary>
        [Test]
        public async Task ChangedAttributeValueTypeValidationO14SupportTest()
        {
            // <xs:simpleType name="ST_DecimalNumberOrPercent">
            //  <xs:union memberTypes="ST_Percentage ST_DecimalNumber" />
            // </xs:simpleType>
            // <xs:simpleType name="ST_Percentage">
            //  <xs:annotation>
            //    <xs:documentation>Percentage</xs:documentation>
            //  </xs:annotation>
            //  <xs:restriction base="xsd:int" />
            // </xs:simpleType>
            var element = new Zoom();

            // ***** good case ******

            // the following attributes are valid in both Office2007 and Office2010.
            element.Percent = "10";
            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** error case ******

            // following are invalid for both Office2007 and Office2010
            element.Percent = "foo";
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:zoom[1]");

            actual = O14Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeUnionFailedEx");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:zoom[1]");

            // A valid value for Office2010 but is invalid for Office2007.
            element.Percent = "10%";

            // should report error in Office2007 validator.
            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_AttributeValueDataTypeDetailed");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:zoom[1]");

            // should NOT report error in Office2010 validator.
            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();
        }

        /// <summary>
        /// Test new Office2010 new added attributes / elements validation.
        /// </summary>
        [Test]
        public async Task SchemaValidationO14SupportTest2()
        {
            var element = new TableLook();
            var tblPr = new DocumentFormat.OpenXml.Wordprocessing.TableProperties(element);

            // ***** good case ******

            // the following attributes are valid in both Office2007 and Office2010.
            element.Val = "FF00";
            var actual = O12Validator.Validate(tblPr);
            await Assert.That(actual).IsEmpty();

            actual = O14Validator.Validate(tblPr);
            await Assert.That(actual).IsEmpty();

            //// ***** error case ******

            //// following are invalid for both Office2007 and Office2010
            element.SetAttribute(new OpenXmlAttribute("foo", "bar", "http://foo", "egg"));
            actual = O12Validator.Validate(tblPr);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_UndeclaredAttribute");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:tblPr[1]/w:tblLook[1]");

            actual = O14Validator.Validate(tblPr);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_UndeclaredAttribute");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:tblPr[1]/w:tblLook[1]");
            element.RemoveAttribute("bar", "http://foo");

            // The w:firstRow only valid in Office2010.
            element.FirstRow = true;

            // should report error in Office2007 validator.
            actual = O12Validator.Validate(tblPr);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_UndeclaredAttribute");
            await Assert.That(actual.First().Path.XPath).IsEqualTo("/w:tblPr[1]/w:tblLook[1]");
            await Assert.That(actual.First().Description).IsEqualTo("The 'http://schemas.openxmlformats.org/wordprocessingml/2006/main:firstRow' attribute is not declared.");

            // should NOT report error in Office2010 validator.
            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            // ***** good case ******
            var compat = new Compatibility();

            compat.AdjustLineHeightInTable = new AdjustLineHeightInTable();
            actual = O12Validator.Validate(compat);
            await Assert.That(actual).IsEmpty();

            actual = O14Validator.Validate(compat);
            await Assert.That(actual).IsEmpty();

            //// ***** error case ******

            // The CompatibilitySetting only valid in Office2010.
            var o14element = compat.AppendChild(new CompatibilitySetting() { Name = CompatSettingNameValues.CompatibilityMode, Uri = "foo", Val = "12" });
            actual = O12Validator.Validate(compat);

            // should report error in O12
            // In M5, it is also avalilabe in O12, so disable this block
            await Assert.That(actual).IsEmpty();

            // Assert.Same(compat, actual.First().Node);
            // Assert.Same(o14element, actual.First().RelatedNode);
            // Assert.Equal(ValidationErrorType.Schema, actual.First().ErrorType);
            // Assert.Equal("Sch_UnexpectedElementContentExpectingComplex", actual.First().Id);

            // should not report error in O14
            actual = O14Validator.Validate(compat);
            await Assert.That(actual).IsEmpty();

            // append
            var errorElement = compat.AppendChild(new CachedColumnBalance());

            actual = O12Validator.Validate(compat);

            // should report error in O12
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().Node).IsSameReferenceAs(compat);
            await Assert.That(actual.First().RelatedNode).IsSameReferenceAs(errorElement);
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(actual.First().Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);

            // should report error in O14 because the last element is our of order.
            actual = O14Validator.Validate(compat);
            await Assert.That(actual).HasSingleItem();
            await Assert.That(actual.First().Node).IsSameReferenceAs(compat);
            await Assert.That(actual.First().RelatedNode).IsSameReferenceAs(errorElement);
            await Assert.That(actual.First().ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(actual.First().Id).IsEqualTo("Sch_UnexpectedElementContentExpectingComplex");
            await Assert.That(actual.First().Description).DoesNotContain(ValidationErrorStrings.FmtListOfPossibleElements);
        }

        /// <summary>
        /// Test schema validation on elements with MC attributes.
        /// </summary>
        [Test]
        public async Task SchemaValidationOnMcAttributeTest()
        {
            var xml = "<w:document xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14\" " +
                        "xmlns:w14=\"http://schemas.microsoft.com/office/word/2007/5/30/wordml\" " +
                        "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p w14:paraId=\"017B6C57\" w14:editId=\"32F17AD3\" w:rsidR=\"00A35C47\"  /></w:body></w:document>";

            var element = new Document(xml);

            var actual = O12Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();
        }

        /// <summary>
        /// A test for the namespace .
        /// </summary>
        [Test]
        public async Task NamespaceTest()
        {
            // the "w14" is a beta namespace in this xml fragment.
            var xml = "<w:document xmlns:w14=\"http://schemas.microsoft.com/office/word/2007/5/30/wordml\" " +
                "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" " +
            "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" mc:Ignorable=\"w14\"><w:body><w:p w:rsidR=\"00A35C47\" w14:paraId=\"017B6C57\" w14:editId=\"32F17AD3\" /></w:body></w:document>";

            var element = new Document(xml);
            var p = element.Body.FirstChild as DocumentFormat.OpenXml.Wordprocessing.Paragraph;
            await Assert.That(p.ParagraphId).IsNull(); // the w14:paraId in the xml has different namespace than expected.
            await Assert.That(element.OuterXml).IsEqualTo(xml);

            // set a O14 paraId
            p.ParagraphId = "0000FFFF";
            await Assert.That(p.ParagraphId).IsNotNull();

            var actual = O12Validator.Validate(element);

            var items = actual.ToList();
            await Assert.That(items).Count().IsEqualTo(1);
            await Assert.That(items[0].Node).IsSameReferenceAs(p);
            await Assert.That(items[0].RelatedNode).IsNull();
            await Assert.That(items[0].ErrorType).IsEqualTo(ValidationErrorType.Schema);
            await Assert.That(items[0].Id).IsEqualTo("Sch_UndeclaredAttribute");
            await Assert.That(items[0].Path.XPath).IsEqualTo("/w:document[1]/w:body[1]/w:p[1]");

            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();

            var outerxml = element.OuterXml;
            var newElement = new Document(outerxml);
            p = element.Body.FirstChild as DocumentFormat.OpenXml.Wordprocessing.Paragraph;
            await Assert.That(p.TextId).IsNull();
            await Assert.That(p.ParagraphId).IsNotNull();

            actual = O12Validator.Validate(element);
            await Assert.That(actual).HasSingleItem();

            actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();
        }

        #endregion

        /// <summary>
        /// A test for Validate(OpenXmlPackage) - validating a document opened with a different version.
        /// </summary>
        [Test]
        public async Task VersionMismatchValidatingTest()
        {
            using (var stream = GetStream(TestFiles.Complex0docx))
            {
                // use OpenXmlPackage
                using (var wordTestDocument = WordprocessingDocument.Open(stream, false, new OpenSettings() { MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2010) }))
                {
                    IEnumerable<ValidationErrorInfo> actual;

                    // Office2010
                    actual = O14Validator.Validate(wordTestDocument);
                    await Assert.That(actual).HasSingleItem(); // The value 'actual' should contain one validation error for 'doNotEmbedSmartTags' in the test document.

                    // the following line should throw exception.
                    Assert.ThrowsExactly<System.InvalidOperationException>(() =>
                    {
                        actual = O12Validator.Validate(wordTestDocument);
                    });
                }
            }
        }

        /// <summary>
        /// A test for Validate(OpenXmlPackage) - validating a document opened with a different version.
        /// </summary>
        [Test]
        public async Task VersionMismatchPartValidatingTest()
        {
            using (var stream = GetStream(TestFiles.Complex0docx))
            using (var wordTestDocument = WordprocessingDocument.Open(stream, false, new OpenSettings() { MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2007) }))
            {
                var actual = O12Validator.Validate(wordTestDocument.MainDocumentPart);
                await Assert.That(actual).IsEmpty();

                Assert.ThrowsExactly<System.InvalidOperationException>(() => O14Validator.Validate(wordTestDocument.MainDocumentPart));
            }
        }

        [Test]
        public async Task EmptyPartRootElementValidatingTest()
        {
            using (Stream stream = new MemoryStream())
            using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                document.AddMainDocumentPart();

                var errors = O14Validator.Validate(document);
                var info = errors.FirstOrDefault();

                await Assert.That(errors).HasSingleItem();
                await Assert.That(info.Id).IsEqualTo("Sch_MissingPartRootElement");
                await Assert.That(info.Description).IsEqualTo("The '/word/document.xml' part is missing its root element.");
                await Assert.That(info.ErrorType).IsEqualTo(ValidationErrorType.Schema);
            }
        }
    }
}
