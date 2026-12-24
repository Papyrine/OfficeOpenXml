// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Validation;
using OfficeOpenXml.Wordprocessing;
using static OfficeOpenXml.Tests.TestAssets;
using Sources = OfficeOpenXml.Bibliography.Sources;

namespace OfficeOpenXml.Tests
{
    public class OpenXmlValidatorTest
    {
        OpenXmlValidator O12Validator { get; }

        OpenXmlValidator O14Validator { get; }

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
            var log = new ValidationLog();

            // ***** good case ******
            // <xsd:complexType name="CT_Boolean">
            //  <xsd:attribute name="val" type="xsd:boolean" use="optional" default="true">
            // </xsd:complexType>
            var element = new Drawing.Charts.Overlay();

            // ***** good case ******
            element.Val = true;
            log.Validate(O12Validator, element);

            element.Val = false;
            log.Validate(O12Validator, element);

            element.Val.InnerText = "false";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "true";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "0";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "1";
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val.InnerText = string.Empty;
            log.Validate(O12Validator, element);

            element.Val.InnerText = "FALSE";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "off";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "00";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating byte attribute.
        /// </summary>
        [Test]
        public async Task SByteAttributeValidationTest()
        {
            var log = new ValidationLog();

            // <xsd:simpleType name="ST_RotX">
            //  <xsd:restriction base="xsd:byte">
            //    <xsd:minInclusive value="-90" />
            //    <xsd:maxInclusive value="90" />
            //  </xsd:restriction>
            // </xsd:simpleType>

            // <xsd:complexType name="CT_RotX">
            //  <xsd:attribute name="val" type="ST_RotX" default="0">
            // </xsd:complexType>
            var element = new Drawing.Charts.RotateX();

            // ***** good case ******
            element.Val = 0;
            log.Validate(O12Validator, element);

            element.Val = -10;
            log.Validate(O12Validator, element);

            element.Val = -90;
            log.Validate(O12Validator, element);

            element.Val = 90;
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val.InnerText = "abc";
            log.Validate(O12Validator, element);

            // sbyte overflow
            element.Val.InnerText = "128";
            log.Validate(O12Validator, element);

            // sbyte overflow
            element.Val.InnerText = "-129";
            log.Validate(O12Validator, element);

            element.Val = -91;
            log.Validate(O12Validator, element);

            element.Val = 91;
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating unsignedByte attribute.
        /// </summary>
        [Test]
        public async Task ByteAttributeValidationTest()
        {
            var log = new ValidationLog();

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
            var element = new Drawing.Charts.HoleSize();

            // ***** good case ******
            element.Val = 2;
            var actual = log.Validate(O12Validator, element);

            element.Val = 1;
            actual = log.Validate(O12Validator, element);

            element.Val = 90;
            actual = log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val.InnerText = "abc";
            actual = log.Validate(O12Validator, element);

            // byte overflow
            element.Val.InnerText = "256";
            actual = log.Validate(O12Validator, element);

            // byte overflow
            element.Val.InnerText = "-1";
            actual = log.Validate(O12Validator, element);

            element.Val = 0;
            actual = log.Validate(O12Validator, element);

            // element.Val = 9;
            // actual = O12Validator.Validate(element);
            // Assert.Equal(1, actual.Count());
            // Assert.Equal(ValidationErrorType.Schema, actual.First().ErrorType);
            // Assert.Equal("Sch_AttributeValueDataTypeDetailed", actual.First().Id);
            // Assert.True(actual.First().Description.EndsWith(" The MinInclusive constraint failed."));
            element.Val = 91;
            actual = log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating short value.
        /// </summary>
        [Test]
        public async Task Int16ValueValidationTest()
        {
            var log = new ValidationLog();

            // no such attribute in Ecma376
            // only one in element
            var element = new VariantTypes.VTShort();

            // ***** good case ******
            element.Text = "20";
            log.Validate(O12Validator, element);

            element.Text = "+20";
            log.Validate(O12Validator, element);

            element.Text = "-20";
            log.Validate(O12Validator, element);

            element.Text = short.MinValue.ToString();
            log.Validate(O12Validator, element);

            element.Text = short.MaxValue.ToString();
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Text = "abc";
            log.Validate(O12Validator, element);

            // Int16 overflow
            element.Text = "65536";
            log.Validate(O12Validator, element);

            // Int16 overflow
            element.Text = "-65536";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating unsignedShort attribute.
        /// </summary>
        [Test]
        public async Task UInt16AttributeValidationTest()
        {
            var log = new ValidationLog();

            // <xsd:simpleType name="ST_HPercent">
            //  <xsd:restriction base="xsd:unsignedShort">
            //    <xsd:minInclusive value="5" />
            //    <xsd:maxInclusive value="500" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_HPercent">
            //  <xsd:attribute name="val" type="ST_HPercent" default="100">
            // </xsd:complexType>
            var element = new Drawing.Charts.HeightPercent();

            // ***** good case ******
            element.Val = 20;
            log.Validate(O12Validator, element);

            element.Val = 5;
            log.Validate(O12Validator, element);

            element.Val = 500;
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val.InnerText = "abc";
            log.Validate(O12Validator, element);

            // UInt16 overflow
            element.Val.InnerText = "65536";
            log.Validate(O12Validator, element);

            // UInt16 overflow
            element.Val.InnerText = "-1";
            log.Validate(O12Validator, element);

            element.Val = 0;
            log.Validate(O12Validator, element);

            element.Val = 4;
            log.Validate(O12Validator, element);

            element.Val = 501;
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating Int32 attribute.
        /// </summary>
        [Test]
        public async Task Int32AttributeValidationTest()
        {
            var log = new ValidationLog();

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
            log.Validate(O12Validator, element);

            element.Val = 100;
            log.Validate(O12Validator, element);

            element.Val = 21600000 - 1;
            log.Validate(O12Validator, element);

            element.Val.InnerText = "0";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "+0";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "-0";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "100";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "+100";
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val = new Int32Value();
            element.Val.InnerText = "abc";
            log.Validate(O12Validator, element);

            element.Val = -1;
            log.Validate(O12Validator, element);

            element.Val = 21600000;
            log.Validate(O12Validator, element);

            element.Val = 21600000 * 2;
            log.Validate(O12Validator, element);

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
            var outerShadow = new OuterShadow(
                new PresetColor
                {
                    Val = PresetColorValues.AliceBlue
                });

            // ***** good case ******
            outerShadow.HorizontalSkew = 0;
            log.Validate(O12Validator, outerShadow);

            outerShadow.HorizontalSkew = -5400000 + 1;
            log.Validate(O12Validator, outerShadow);

            outerShadow.HorizontalSkew = 5400000 - 1;
            log.Validate(O12Validator, outerShadow);

            // ***** error case ******
            outerShadow.HorizontalSkew = new Int32Value();
            outerShadow.HorizontalSkew.InnerText = "abc";
            log.Validate(O12Validator, outerShadow);

            outerShadow.HorizontalSkew = -5400000;
            log.Validate(O12Validator, outerShadow);

            outerShadow.HorizontalSkew = 5400000;
            log.Validate(O12Validator, outerShadow);

            outerShadow.HorizontalSkew = 5400000 * 2;
            log.Validate(O12Validator, outerShadow);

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
            var autoNum = new AutoNumberedBullet
            {
                Type = TextAutoNumberSchemeValues.AlphaLowerCharacterParenBoth
            };

            // ***** good case ******

            // ***** good case ******
            autoNum.StartAt = 1;
            log.Validate(O12Validator, autoNum);

            autoNum.StartAt = 100;
            log.Validate(O12Validator, autoNum);

            autoNum.StartAt = 32767;
            log.Validate(O12Validator, autoNum);

            // ***** error case ******
            autoNum.StartAt = new Int32Value();
            autoNum.StartAt.InnerText = "abc";
            log.Validate(O12Validator, autoNum);

            autoNum.StartAt = -1;
            log.Validate(O12Validator, autoNum);

            autoNum.StartAt = 0;
            log.Validate(O12Validator, autoNum);

            autoNum.StartAt = 32767 + 1;
            log.Validate(O12Validator, autoNum);

            autoNum.StartAt = 32767 * 2;
            log.Validate(O12Validator, autoNum);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating Int32 value.
        /// </summary>
        [Test]
        public async Task Int32ValueValidationTest()
        {
            var log = new ValidationLog();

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
            var element = new OfficeOpenXml.Drawing.Spreadsheet.ColumnId();

            // ***** good case ******
            element.Text = "0";
            log.Validate(O12Validator, element);

            element.Text = "-00";
            log.Validate(O12Validator, element);

            element.Text = "20";
            log.Validate(O12Validator, element);

            element.Text = "+0020";
            log.Validate(O12Validator, element);

            element.Text = int.MaxValue.ToString();
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Text = "abc";
            log.Validate(O12Validator, element);

            // Int32 overflow
            element.Text = "2147483648";
            log.Validate(O12Validator, element);

            element.Text = "-1";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating UInt32 attribute.
        /// </summary>
        [Test]
        public async Task UInt32AttributeValidationTest()
        {
            var log = new ValidationLog();

            // <xsd:simpleType name="ST_BubbleScale">
            //  <xsd:restriction base="xsd:unsignedInt">
            //    <xsd:minInclusive value="0" />
            //    <xsd:maxInclusive value="300" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_BubbleScale">
            //  <xsd:attribute name="val" type="ST_BubbleScale" default="100">
            // </xsd:complexType>
            var element = new Drawing.Charts.BubbleScale();

            // ***** good case ******
            element.Val = 0;
            log.Validate(O12Validator, element);

            element.Val = 100;
            log.Validate(O12Validator, element);

            element.Val = 300;
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val = new UInt32Value();
            element.Val.InnerText = "abc";
            log.Validate(O12Validator, element);

            element.Val = 300 + 1;
            log.Validate(O12Validator, element);

            element.Val = 300 * 2;
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating int attribute.
        /// </summary>
        [Test]
        public async Task Int32AttributeValidationTest2()
        {
            var log = new ValidationLog();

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
            var element = new Presentation.SlideSize();
            element.Cy = 914400;

            // ***** good case ******
            element.Cx = 914400 + 914400;
            log.Validate(O12Validator, element);

            element.Cx = 914400;
            log.Validate(O12Validator, element);

            element.Cx.InnerText = "914400";
            log.Validate(O12Validator, element);

            element.Cx.InnerText = "+914400";
            log.Validate(O12Validator, element);

            element.Cx = 51206400;
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Cx.InnerText = "abc";
            log.Validate(O12Validator, element);

            // Int64 overflow
            element.Cx.InnerText = "9223372036854775808";
            log.Validate(O12Validator, element);

            // INt64 overflow
            element.Cx.InnerText = "-9223372036854775808";
            log.Validate(O12Validator, element);

            element.Cx = -1;
            log.Validate(O12Validator, element);

            element.Cx = 914400 - 1;
            log.Validate(O12Validator, element);

            element.Cx = 51206400 + 1;
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating long attribute.
        /// </summary>
        [Test]
        public async Task Int64AttributeValidationTest()
        {
            var log = new ValidationLog();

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
            var element = new ChildExtents();
            element.Cy = 914400;

            // ***** good case ******
            element.Cx = 914400 + 914400;
            log.Validate(O12Validator, element);

            element.Cx = 914400;
            log.Validate(O12Validator, element);

            element.Cx.InnerText = "914400";
            log.Validate(O12Validator, element);

            element.Cx.InnerText = "+914400";
            log.Validate(O12Validator, element);

            element.Cx = 51206400;
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Cx.InnerText = "abc";
            log.Validate(O12Validator, element);

            // Int64 overflow
            element.Cx.InnerText = "9223372036854775808";
            log.Validate(O12Validator, element);

            // INt64 overflow
            element.Cx.InnerText = "-9223372036854775809";
            log.Validate(O12Validator, element);

            element.Cx = -2147483647L;
            log.Validate(O12Validator, element);

            element.Cx = 0 - 1;
            log.Validate(O12Validator, element);

            element.Cx = 2147483647L + 1;
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating unsignedLong value.
        /// </summary>
        [Test]
        public async Task UInt64ValueValidationTest()
        {
            var log = new ValidationLog();

            // only one in element
            var element = new VariantTypes.VTUnsignedInt64();

            // ***** good case ******
            element.Text = "20";
            log.Validate(O12Validator, element);

            element.Text = ulong.MinValue.ToString();
            log.Validate(O12Validator, element);

            element.Text = uint.MaxValue.ToString();
            log.Validate(O12Validator, element);

            element.Text = ulong.MaxValue.ToString();
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Text = "abc";
            log.Validate(O12Validator, element);

            // UInt64 overflow
            element.Text = "18446744073709551616";
            log.Validate(O12Validator, element);

            // UInt64 overflow
            element.Text = "-1";
            log.Validate(O12Validator, element);

            // unsigned int64 can not have "+"
            element.Text = "+20";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating float attribute.
        /// </summary>
        [Test]
        public async Task FloatAttributeValidationTest()
        {
            var log = new ValidationLog();

            // <xsd:complexType name="CT_TLAnimVariantFloatVal">
            //  <xsd:attribute name="val" type="xsd:float" use="required">
            // </xsd:complexType>
            var element = new Presentation.FloatVariantValue();

            // ***** good case ******
            element.Val = float.MinValue;
            log.Validate(O12Validator, element);

            element.Val = 10000.001F;
            log.Validate(O12Validator, element);

            element.Val = 10.23e4F;
            log.Validate(O12Validator, element);

            element.Val = float.MaxValue;
            log.Validate(O12Validator, element);

            element.Val = float.Epsilon;
            log.Validate(O12Validator, element);

            element.Val = float.NegativeInfinity;
            log.Validate(O12Validator, element);

            element.Val = float.PositiveInfinity;
            log.Validate(O12Validator, element);

            // NaN (not a number)
            element.Val = float.NaN;
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val.InnerText = "abc";
            log.Validate(O12Validator, element);

#if NETFRAMEWORK // Fails due to https://github.com/dotnet/coreclr/issues/27898
            // float overflow
            element.Val.InnerText = "-3.402823e39";
            log.Validate(O12Validator, element);

            // float overflow
            element.Val.InnerText = "3.402823e39";
            log.Validate(O12Validator, element);
#endif

            await Verify(log.ToString()).UniqueForRuntime();
        }

        /// <summary>
        /// A test for Validate(element) - validating double attribute.
        /// </summary>
        [Test]
        public async Task DoubleAttributeValidationTest()
        {
            var log = new ValidationLog();

            // <xsd:simpleType name="ST_AxisUnit">
            //  <xsd:restriction base="xsd:double">
            //    <xsd:minExclusive value="0" />
            //  </xsd:restriction>
            // </xsd:simpleType>

            // <xsd:complexType name="CT_AxisUnit">
            //  <xsd:attribute name="val" type="ST_AxisUnit" use="required">
            // </xsd:complexType>
            var element = new Drawing.Charts.MajorUnit();

            // ***** good case ******
            element.Val = 10000.001;
            log.Validate(O12Validator, element);

            element.Val = 10.23e4;
            log.Validate(O12Validator, element);

            element.Val = double.MaxValue;
            log.Validate(O12Validator, element);

            element.Val = double.Epsilon;
            log.Validate(O12Validator, element);

            element.Val = double.PositiveInfinity;
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val.InnerText = "abc";
            log.Validate(O12Validator, element);

#if NETFRAMEWORK // Fails due to https://github.com/dotnet/coreclr/issues/27898
            // double overflow
            element.Val.InnerText = "-1.79769313486232e309";
            log.Validate(O12Validator, element);

            // double overflow
            element.Val.InnerText = "1.79769313486232e309";
            log.Validate(O12Validator, element);
#endif

            element.Val = 0;
            log.Validate(O12Validator, element);

            element.Val = 0 - double.Epsilon;
            log.Validate(O12Validator, element);

            element.Val = double.NegativeInfinity;
            log.Validate(O12Validator, element);

            // NaN (not a number)
            element.Val = double.NaN;
            log.Validate(O12Validator, element);

            // <xsd:simpleType name="ST_LogBase">
            //  <xsd:restriction base="xsd:double">
            //    <xsd:minInclusive value="2" />
            //    <xsd:maxInclusive value="1000" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_LogBase">
            //  <xsd:attribute name="val" type="ST_LogBase" use="required">
            // </xsd:complexType>
            var logBase = new Drawing.Charts.LogBase();

            // ***** good case ******
            logBase.Val = 2.0;
            log.Validate(O12Validator, logBase);

            logBase.Val = 200;
            log.Validate(O12Validator, logBase);

            logBase.Val = 1000.0;
            log.Validate(O12Validator, logBase);

            // ***** error case ******
            logBase.Val.InnerText = "abc";
            log.Validate(O12Validator, logBase);

            logBase.Val = -1;
            log.Validate(O12Validator, logBase);

            // ******************** double.Epsilon is too small so ((double)2.0) - double.Epsilon == 2.0
            logBase.Val = 2.0 - 0.1;
            log.Validate(O12Validator, logBase);

            logBase.Val = 1000.0 + 0.1;
            log.Validate(O12Validator, logBase);

            await Verify(log.ToString()).UniqueForRuntime();
        }

        /// <summary>
        /// A test for Validate(element) - validating decimal attribute.
        /// </summary>
        [Test]
        public async Task DecimalAttributeValidationTest()
        {
            var log = new ValidationLog();

            // <xsd:complexType name="CT_Arc">
            //  <xsd:sequence>
            //    <xsd:group ref="EG_ShapeElements" minOccurs="0" maxOccurs="unbounded" />
            //  </xsd:sequence>
            //  <xsd:attributeGroup ref="AG_AllCoreAttributes" />
            //  <xsd:attributeGroup ref="AG_AllShapeAttributes" />
            //  <xsd:attribute name="startAngle" type="xsd:decimal" use="optional">
            //  <xsd:attribute name="endAngle" type="xsd:decimal" use="optional">
            // </xsd:complexType>
            var element = new Vml.Arc();

            // ***** good case ******
            element.StartAngle = decimal.MaxValue;
            log.Validate(O12Validator, element);

            element.StartAngle = 100000.002M;
            log.Validate(O12Validator, element);

            element.StartAngle.InnerText = "+100000.002";
            log.Validate(O12Validator, element);

            element.StartAngle.InnerText = "-100000.002";
            log.Validate(O12Validator, element);

            element.StartAngle = decimal.MinusOne;
            log.Validate(O12Validator, element);

            element.StartAngle = decimal.MinValue;
            log.Validate(O12Validator, element);

            element.StartAngle = decimal.One;
            log.Validate(O12Validator, element);

            element.StartAngle = decimal.Zero;
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.StartAngle.InnerText = "abc";
            log.Validate(O12Validator, element);

            // decimal overflow
            element.StartAngle.InnerText = "-79228162514264337593543950336";
            log.Validate(O12Validator, element);

            // decimal overflow
            element.StartAngle.InnerText = "79228162514264337593543950336";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating integer attribute.
        /// </summary>
        [Test]
        public async Task IntegerAttributeValidationTest()
        {
            var log = new ValidationLog();

            // <xsd:simpleType name="ST_Integer2">
            //  <xsd:restriction base="xsd:integer">
            //    <xsd:minInclusive value="-2" />
            //    <xsd:maxInclusive value="2" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            // <xsd:complexType name="CT_Integer2">
            //  <xsd:attribute name="val" type="ST_Integer2" use="required">
            // </xsd:complexType>
            var element = new Math.ArgumentSize();

            // ***** good case ******
            element.Val = -2;
            log.Validate(O12Validator, element);

            element.Val = 2;
            log.Validate(O12Validator, element);

            element.Val = 0;
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val.InnerText = "abc";
            log.Validate(O12Validator, element);

            element.Val = -3;
            log.Validate(O12Validator, element);

            element.Val = 3;
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating nonNegativeInteger attribute.
        /// </summary>
        [Test]
        public async Task NonNegativeIntegerValueValidationTest()
        {
            var log = new ValidationLog();

            // <xsd:element name="ScriptLanguage" type="xsd:nonNegativeInteger">
            var element = new OfficeOpenXml.Vml.Spreadsheet.ScriptLanguage();

            // ***** good case ******
            element.Text = "20";
            log.Validate(O12Validator, element);

            element.Text = "+20";
            log.Validate(O12Validator, element);

            element.Text = "0";
            log.Validate(O12Validator, element);

            element.Text = "-0";
            log.Validate(O12Validator, element);

            element.Text = uint.MaxValue.ToString();
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Text = "abc";
            log.Validate(O12Validator, element);

            // negative integer is error.
            element.Text = "-1";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating positiveInteger attribute.
        /// </summary>
        [Test]
        public async Task PositiveIntegerAttributeValidationTest()
        {
            var log = new ValidationLog();

            // In vml-wordprocessingDrawing
            // <xsd:complexType name="CT_Border">
            //  <xsd:attribute name="type" type="ST_BorderType" use="optional">
            //  <xsd:attribute name="width" type="xsd:positiveInteger" use="optional">
            //  <xsd:attribute name="shadow" type="ST_BorderShadow" use="optional">
            // </xsd:complexType>
            var element = new OfficeOpenXml.Vml.Wordprocessing.TopBorder();

            // ***** good case ******
            element.Width = 1;
            log.Validate(O12Validator, element);

            element.Width = 2;
            log.Validate(O12Validator, element);

            element.Width = 1000;
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Width.InnerText = "abc";
            log.Validate(O12Validator, element);

            element.Width = 0;
            log.Validate(O12Validator, element);

            element.Width = -3;
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating dateTime attribute.
        /// </summary>
        [Test]
        public async Task DateTimeAttributeValidationTest()
        {
            var log = new ValidationLog();

            // <xsd:simpleType name="ST_DateTime">
            //  <xsd:annotation>
            //    <xsd:documentation>Standard Date and Time Storage Format</xsd:documentation>
            //  </xsd:annotation>
            //  <xsd:restriction base="xsd:dateTime" />
            // </xsd:simpleType>
            var element = new SdtContentDate();

            // ***** good case ******
            element.FullDate = DateTime.MinValue;
            log.Validate(O12Validator, element);

            element.FullDate = DateTime.MaxValue;
            log.Validate(O12Validator, element);

            element.FullDate = DateTime.Now;
            await Assert.That(O12Validator.Validate(element)).IsEmpty();

            element.FullDate = DateTime.Today;
            await Assert.That(O12Validator.Validate(element)).IsEmpty();

            element.FullDate = DateTime.UtcNow;
            await Assert.That(O12Validator.Validate(element)).IsEmpty();

            element.FullDate.InnerText = XmlConvert.ToString(DateTime.Now, XmlDateTimeSerializationMode.Local);
            await Assert.That(O12Validator.Validate(element)).IsEmpty();

            element.FullDate.InnerText = XmlConvert.ToString(DateTime.Today, XmlDateTimeSerializationMode.RoundtripKind);
            await Assert.That(O12Validator.Validate(element)).IsEmpty();

            element.FullDate.InnerText = XmlConvert.ToString(DateTime.UtcNow, XmlDateTimeSerializationMode.Utc);
            await Assert.That(O12Validator.Validate(element)).IsEmpty();

            // ***** error case ******
            element.FullDate.InnerText = "abc";
            log.Validate(O12Validator, element);

            element.FullDate.InnerText = "123";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating enum attribute.
        /// </summary>
        [Test]
        public async Task EnumAttributeValidationTest()
        {
            var log = new ValidationLog();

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
            log.Validate(O12Validator, element);

            element.Val = FontFamilyValues.Decorative;
            log.Validate(O12Validator, element);

            element.Val = FontFamilyValues.Modern;
            log.Validate(O12Validator, element);

            element.Val = FontFamilyValues.Roman;
            log.Validate(O12Validator, element);

            element.Val = FontFamilyValues.Script;
            log.Validate(O12Validator, element);

            element.Val = FontFamilyValues.Swiss;
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val.InnerText = string.Empty;
            log.Validate(O12Validator, element);

            element.Val.InnerText = "Noo";
            log.Validate(O12Validator, element);

            // Invalid character case.
            element.Val.InnerText = "Auto";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating enum value.
        /// </summary>
        [Test]
        public async Task EnumValueValidationTest()
        {
            var log = new ValidationLog();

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
            var element = new Bibliography.SourceType();

            // ***** good case ******
            element.Text = "ArticleInAPeriodical";
            log.Validate(O12Validator, element);

            element.Text = "Art";
            log.Validate(O12Validator, element);

            element.Text = "Interview";
            log.Validate(O12Validator, element);

            element.Text = "Misc";
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Text = string.Empty;
            log.Validate(O12Validator, element);

            element.Text = "abc";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating string attribute.
        /// </summary>
        [Test]
        public async Task StringAttributeValidationTest()
        {
            var log = new ValidationLog();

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
            var actual = log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val = null;
            actual = log.Validate(O12Validator, element);

            element.Val = string.Empty;
            actual = log.Validate(O12Validator, element);

            element.Val.InnerText = "0101";
            actual = log.Validate(O12Validator, element);

            element.Val = "0101010101010";
            actual = log.Validate(O12Validator, element);

            // pattern invalid
            element.Val = "010101010102";
            actual = log.Validate(O12Validator, element);

            // pattern invalid
            element.Val = "invalid";
            actual = log.Validate(O12Validator, element);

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
            actual = log.Validate(O12Validator, sources);

            sources.StyleName = "Style1";
            actual = log.Validate(O12Validator, sources);

            sources.StyleName = "1234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890" +
                                "1234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890" +
                                "1234567890123456789012345678901234567890123456789012345";
            actual = log.Validate(O12Validator, sources);

            // ***** error case ******
            sources.StyleName = "1234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890" +
                                "1234567890123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890" +
                                "12345678901234567890123456789012345678901234567890123456";
            actual = log.Validate(O12Validator, sources);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating string pattern on attribute.
        /// </summary>
        [Test]
        public async Task StringPatternAttributeValidationTest()
        {
            var log = new ValidationLog();

            // <xsd:simpleType name="ST_Cy">
            //  <xsd:annotation>
            //    <xsd:documentation>Currency Simple Type</xsd:documentation>
            //  </xsd:annotation>
            //  <xsd:restriction base="xsd:string">
            //    <xsd:pattern value="\s*[0-9]*\.[0-9]{4}\s*" />
            //  </xsd:restriction>
            // </xsd:simpleType>
            var element = new VariantTypes.VTCurrency();

            // ***** good case ******
            element.Text = ".1234";
            log.Validate(O12Validator, element);

            element.Text = ".1234 ";
            log.Validate(O12Validator, element);

            element.Text = " .1234";
            log.Validate(O12Validator, element);

            element.Text = "456.1234";
            log.Validate(O12Validator, element);

            element.Text = "    0.1234    ";
            log.Validate(O12Validator, element);

            // ***** error case ******

            // pattern invalid
            element.Text = string.Empty;
            log.Validate(O12Validator, element);

            element.Text = "12";
            log.Validate(O12Validator, element);

            element.Text = "12.345";
            log.Validate(O12Validator, element);

            element.Text = "12.34567";
            log.Validate(O12Validator, element);

            element.Text = "12. 345";
            log.Validate(O12Validator, element);

            element.Text = "1 2.345";
            log.Validate(O12Validator, element);

            element.Text = "ABCD";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating NCName attribute.
        /// </summary>
        [Test]
        public async Task NcnameAttributeValidationTest()
        {
            var log = new ValidationLog();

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
            log.Validate(O12Validator, element);

            element.Element = "_b";
            log.Validate(O12Validator, element);

            element.Element = "_b-a";
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Element = "a:b";
            log.Validate(O12Validator, element);

            var strBuilder = new StringBuilder(256);
            for (var i = 0; i < 256; i++)
            {
                strBuilder.Append('A');
            }

            element.Element = strBuilder.ToString();
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating token attribute.
        /// </summary>
        [Test]
        public async Task TokenAttributeValidationTest()
        {
            var log = new ValidationLog();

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
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val = string.Empty;
            log.Validate(O12Validator, element);

            // should have no internal sequences of two or more spaces
            element.Val = "{6A9B8B6F-    -4BC8-9F70-7020E1357FB2}";
            log.Validate(O12Validator, element);

            // should have no leading or trailing spaces (#x20)
            element.Val = " 6A9B8B6F-5BD2-4BC8-9F70-7020E1357FB2}";
            log.Validate(O12Validator, element);

            // should not contain the carriage return (#xD), line feed (#xA) nor tab (#x9) characters
            element.Val = "{6A9B8B6F-5BD\x9-4BC8-9F70-7020E1357FB2}";
            log.Validate(O12Validator, element);

            // pattern invalid
            element.Val.InnerText = "1234";
            log.Validate(O12Validator, element);

            element.Val = "{*A9B8B6F-5BD2-4BC8-9F70-7020E1357FB2}";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating hexBinary attribute.
        /// </summary>
        [Test]
        public async Task HexBinaryAttributeValidationTest()
        {
            var log = new ValidationLog();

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
            log.Validate(O12Validator, element);

            element.Val = "ABCDEFabcdef12345678";
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val = string.Empty;
            log.Validate(O12Validator, element);

            element.Val.InnerText = "1234";
            log.Validate(O12Validator, element);

            // hexBinary must contain an even number of characters. See bug #648390
            element.Val = "ABCDEFabcdef123456789";
            log.Validate(O12Validator, element);

            // too long
            element.Val = "ABCDEFabcdef1234567890";
            log.Validate(O12Validator, element);

            // invalid 'X'
            element.Val.InnerText = "ABCDEFabcdef1234567X";
            log.Validate(O12Validator, element);

            // invalid 'X'
            element.Val.InnerText = "ABCDEFabcdefX1234567";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating base64Binary attribute.
        /// </summary>
        [Test]
        public async Task Base64BinaryAttributeValidationTest()
        {
            var log = new ValidationLog();

            // ***** good case ******
            var element = new DocumentProtection();
            element.Hash = string.Empty;
            log.Validate(O12Validator, element);

            element.Hash = "fUmpYmCMpTxTA4pfvlhKSAgB848=";
            log.Validate(O12Validator, element);

            element.Hash = "R3k/CLjN768ujxMXkKZOuw==";
            log.Validate(O12Validator, element);

            //// ***** error case ******
            element.Hash = "0";
            log.Validate(O12Validator, element);

            element.Hash = "R3k/CLjN768ujxMXkKZOuw==$";
            log.Validate(O12Validator, element);

            element.Hash = "*R3k/fUmpYmCMpTxTA4pfvlhKSAgB848=";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating base64Binary value.
        /// </summary>
        [Test]
        public async Task Base64BinaryAttributeValidationTest2()
        {
            var log = new ValidationLog();

            // ***** good case ******
            var element = new UniqueTag();
            element.Val = string.Empty;
            log.Validate(O12Validator, element);

            element.Val = "fUmpYmCMpTxTA4pfvlhKSAgB848=";
            log.Validate(O12Validator, element);

            element.Val = "R3k/CLjN768ujxMXkKZOuw==";
            log.Validate(O12Validator, element);

            //// ***** error case ******
            element.Val = "0";
            log.Validate(O12Validator, element);

            element.Val = "R3k/CLjN768ujxMXkKZOuw==$";
            log.Validate(O12Validator, element);

            element.Val = "*R3k/fUmpYmCMpTxTA4pfvlhKSAgB848=";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating anyURI attribute.
        /// </summary>
        [Test]
        public async Task AnyUriAttributeValidationTest()
        {
            var log = new ValidationLog();

            // <xsd:complexType name="CT_Category">
            //  <xsd:attribute name="type" type="xsd:anyURI" use="required">
            //  <xsd:attribute name="pri" type="xsd:unsignedInt" use="required">
            // </xsd:complexType>

            // ***** good case ******
            var element = new OfficeOpenXml.Drawing.Diagrams.Category();
            element.Priority = 1;

            element.Type = string.Empty;
            log.Validate(O12Validator, element);

            element.Type = "http://temp";
            log.Validate(O12Validator, element);

            element.Type = "http://microsoft.com";
            log.Validate(O12Validator, element);

            element.Type = "http://a/b/c/d;p?q";
            log.Validate(O12Validator, element);

            element.Type = "http://a/b/c/g;x?y#s";
            log.Validate(O12Validator, element);

            element.Type = "<>";
            log.Validate(O12Validator, element);

            element.Type = "http://a/../../g";
            log.Validate(O12Validator, element);

            element.Type = "urn:schemas-microsoft-com:office:office";
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Type = "http://temp##s";
            log.Validate(O12Validator, element);

            element.Type = "http:///temp";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating ID attribute.
        /// </summary>
        [Test]
        public async Task IdStringAttributeValidationTest()
        {
            var log = new ValidationLog();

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
            var element = new Office.CustomUI.Item();

            element.Id = "A";
            log.Validate(O12Validator, element);

            element.Id = "\x4E00";
            log.Validate(O12Validator, element);

            element.Id = "A1";
            log.Validate(O12Validator, element);

            element.Id = "_";
            log.Validate(O12Validator, element);

            element.Id = "ABCD";
            log.Validate(O12Validator, element);

            element.Id = "ABCD_1234-XY.00";
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Id = string.Empty;
            log.Validate(O12Validator, element);

            element.Id = "1A";
            log.Validate(O12Validator, element);

            element.Id = ".B";
            log.Validate(O12Validator, element);

            element.Id = "http:///temp";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating QName attribute.
        /// </summary>
        [Test]
        public async Task QNameAttributeValidationTest()
        {
            var log = new ValidationLog();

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
            var element = new Office.CustomUI.QuickAccessToolbarControlClone();
            element.AddNamespaceDeclaration("A", "http://test");

            element.IdQ = "A";
            log.Validate(O12Validator, element);

            element.IdQ = "A:b";
            log.Validate(O12Validator, element);

            element.IdQ = "A1";
            log.Validate(O12Validator, element);

            element.IdQ = "_";
            log.Validate(O12Validator, element);

            element.IdQ = "ABCD";
            log.Validate(O12Validator, element);

            element.IdQ = "ABCD_1234-XY.00";
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.IdQ = string.Empty;
            log.Validate(O12Validator, element);

            element.IdQ = ":";
            log.Validate(O12Validator, element);

            element.IdQ = ":A";
            log.Validate(O12Validator, element);

            element.IdQ = "A:";
            log.Validate(O12Validator, element);

            element.IdQ = "1A";
            log.Validate(O12Validator, element);

            element.IdQ = ".B";
            log.Validate(O12Validator, element);

            element.IdQ = "http:///temp";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating list attribute.
        /// </summary>
        [Test]
        public async Task ListAttributeValidationTest()
        {
            var log = new ValidationLog();

            // ST_AxisType is enum

            // <xsd:simpleType name="ST_AxisTypes">
            //  <xsd:annotation>
            //    <xsd:documentation>Axis Type List</xsd:documentation>
            //  </xsd:annotation>
            //  <xsd:list itemType="ST_AxisType" />
            // </xsd:simpleType>
            var element = new Drawing.Diagrams.PresentationOf();

            // <xsd:simpleType name="ST_CellSpan">
            //  <xsd:restriction base="xsd:string" />
            // </xsd:simpleType>

            // <xsd:simpleType name="ST_CellSpans">
            //  <xsd:list itemType="ST_CellSpan" />
            // </xsd:simpleType>
            var row = new Spreadsheet.Row();

            // ***** good case ******
            row.Spans = new ListValue<StringValue>();
            row.Spans.InnerText = "a";
            log.Validate(O12Validator, row);

            row.Spans.InnerText = "a a";
            log.Validate(O12Validator, row);

            row.Spans.InnerText = "abc";
            log.Validate(O12Validator, row);

            row.Spans.InnerText = "abc 123";
            log.Validate(O12Validator, row);

            row.Spans.InnerText = "abc a  123";
            log.Validate(O12Validator, row);

            // ***** error case ******
            row.Spans.InnerText = string.Empty;
            log.Validate(O12Validator, row);

            row.Spans.InnerText = " ";
            log.Validate(O12Validator, row);

            // <xsd:simpleType name="ST_Ints">
            //  <xsd:list itemType="xsd:int" />
            // </xsd:simpleType>
            // ***** good case ******
            element.Start = new ListValue<Int32Value>();
            element.Start.InnerText = "1";
            log.Validate(O12Validator, element);

            element.Start.InnerText = "1 -2";
            log.Validate(O12Validator, element);

            element.Start.InnerText = "123";
            log.Validate(O12Validator, element);

            element.Start.InnerText = "+123 456";
            log.Validate(O12Validator, element);

            element.Start.InnerText = "123 -4  56";
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Start.InnerText = string.Empty;
            log.Validate(O12Validator, element);

            element.Start.InnerText = "a";
            log.Validate(O12Validator, element);

            element.Start.InnerText = "a 1";
            log.Validate(O12Validator, element);

            element.Start.InnerText = "1 a";
            log.Validate(O12Validator, element);

            element.Start.InnerText = "1 23 4a";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating union attribute.
        /// </summary>
        [Test]
        public async Task UnionAttributeValidationTest()
        {
            var log = new ValidationLog();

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
            var element = new Color();
            element.Val = new StringValue();

            // ***** good case ******
            element.Val.InnerText = "auto";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "123456";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "FF12AB";
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val.InnerText = string.Empty;
            log.Validate(O12Validator, element);

            element.Val.InnerText = "auto1";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "1234567";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "1234";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating union attribute.
        /// </summary>
        [Test]
        public async Task UnionAttributeValidationTest2()
        {
            var log = new ValidationLog();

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
            var element = new DivId();
            element.Val = new StringValue();

            // ***** good case ******
            element.Val.InnerText = "1";
            log.Validate(O12Validator, element);

            element.Val.InnerText = int.MaxValue.ToString();
            log.Validate(O12Validator, element);

            element.Val.InnerText = int.MinValue.ToString();
            log.Validate(O12Validator, element);

            element.Val.InnerText = "-1";
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val.InnerText = string.Empty;
            log.Validate(O12Validator, element);

            element.Val.InnerText = "0";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "-0";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "ABC";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating ST_OnOff attribute.
        /// </summary>
        [Test]
        public async Task OnOffValueValidationTest2()
        {
            var log = new ValidationLog();
            var element = new Bold();

            // ***** good case ******
            log.Validate(O12Validator, element);

            element.Val = true;
            log.Validate(O12Validator, element);

            element.Val = false;
            log.Validate(O12Validator, element);

            element.Val.InnerText = "true";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "false";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "on";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "off";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "1";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "0";
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.Val.InnerText = string.Empty;
            log.Validate(O12Validator, element);

            element.Val.InnerText = "Noo";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "On";
            log.Validate(O12Validator, element);

            element.Val.InnerText = "False";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for Validate(element) - validating ST_TrueFalseBlank attribute.
        /// This type is mapped to TrueFalseBlankValue.
        /// </summary>
        [Test]
        public async Task TrueFalseBlankValueValidationTest2()
        {
            var log = new ValidationLog();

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
            var element = new Vml.ShapeHandle();

            // ***** good case ******
            log.Validate(O12Validator, element);

            element.InvertX = true;
            log.Validate(O12Validator, element);

            element.InvertX = false;
            log.Validate(O12Validator, element);

            element.InvertX.InnerText = "true";
            log.Validate(O12Validator, element);

            element.InvertX.InnerText = "false";
            log.Validate(O12Validator, element);

            element.InvertX.InnerText = "t";
            log.Validate(O12Validator, element);

            element.InvertX.InnerText = "f";
            log.Validate(O12Validator, element);

            element.InvertX.InnerText = string.Empty;
            log.Validate(O12Validator, element);

            // ***** error case ******
            element.InvertX.InnerText = "Noo";
            log.Validate(O12Validator, element);

            element.InvertX.InnerText = "True";
            log.Validate(O12Validator, element);

            element.InvertX.InnerText = "F";
            log.Validate(O12Validator, element);

            await Verify(log.ToString());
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
                    var paragraph = new Wordprocessing.Paragraph(new Body());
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
                    commentsPart.Comments = new Comments();
                    commentsPart.Comments.Save();

                    var commentsPart2 = mainPart.AddExtendedPart(commentsPart.RelationshipType, commentsPart.ContentType, "xml");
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
                    presettationPart.Presentation = new OfficeOpenXml.Presentation.Presentation();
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
            var log = new ValidationLog();
            using (var stream = new MemoryStream())
            {
                using (var wordDoc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
                {
                    var mainPart = wordDoc.AddMainDocumentPart();
                    mainPart.Document = new Document();
                    mainPart.Document.Save();

                    var commentsPart = mainPart.AddNewPart<WordprocessingCommentsPart>();
                    var comments = new Comments();

                    using (var sw = new StreamWriter(commentsPart.GetStream()))
                    {
                        sw.WriteLine("<w:comments xmlns:w=\"{0}\" ><w:comment></w:comment></w:comments>", comments.NamespaceUri);
                    }

                    var validator = new OpenXmlValidator();
                    var errors = log.Validate(validator, commentsPart);

                    commentsPart.UnloadRootElement();

                    using (var sw = new StreamWriter(commentsPart.GetStream()))
                    {
                        sw.WriteLine("<w:comments xmlns:w=\"{0}\" ><w:commentX><invalid></w:comment></w:comments>", comments.NamespaceUri);
                    }

                    errors = log.Validate(validator, commentsPart);
                    await Assert.That(errors.First().Path.PartUri.ToString()).IsEqualTo("/word/comments.xml");
                }
            }

            await Verify(log.ToString());
        }

        /// <summary>
        /// A test for OpenXmlValidator.MaxNumberOfErrors
        /// </summary>
        [Test]
        public async Task MaxErrorsTest()
        {
            var log = new ValidationLog();
            using (var stream = GetStream(TestFiles._5Errors))
            using (var testDocument = WordprocessingDocument.Open(stream, false))
            {
                IEnumerable<ValidationErrorInfo> actual;

                // validate the main document part only
                actual = log.Validate(O12Validator, testDocument);
                actual = log.Validate(O12Validator, testDocument.MainDocumentPart);
                actual = log.Validate(O12Validator, testDocument.MainDocumentPart.Document);

                var savedMaxErrors = O12Validator.MaxNumberOfErrors;

                O12Validator.MaxNumberOfErrors = 4;
                actual = log.Validate(O12Validator, testDocument);
                actual = log.Validate(O12Validator, testDocument.MainDocumentPart);
                actual = log.Validate(O12Validator, testDocument.MainDocumentPart.Document);

                O12Validator.MaxNumberOfErrors = 3;
                actual = log.Validate(O12Validator, testDocument);
                actual = log.Validate(O12Validator, testDocument.MainDocumentPart);
                actual = log.Validate(O12Validator, testDocument.MainDocumentPart.Document);

                O12Validator.MaxNumberOfErrors = 1;
                actual = log.Validate(O12Validator, testDocument);
                actual = log.Validate(O12Validator, testDocument.MainDocumentPart);
                actual = log.Validate(O12Validator, testDocument.MainDocumentPart.Document);

                O12Validator.MaxNumberOfErrors = savedMaxErrors;
            }

            await Verify(log.ToString());
        }

        #endregion

        #region new test regarding O14 support

        /// <summary>
        /// A test for the newly added element.
        /// </summary>
        [Test]
        public async Task DspInDiagramTest()
        {
            var element = new OfficeOpenXml.Office.Drawing.Drawing();
            element.ShapeTree = new OfficeOpenXml.Office.Drawing.ShapeTree(
                                                new OfficeOpenXml.Office.Drawing.GroupShapeNonVisualProperties(
                                                        new OfficeOpenXml.Office.Drawing.NonVisualDrawingProperties
                                                        {
                                                            Id = 0,
                                                            Name = string.Empty
                                                        },
                                                        new OfficeOpenXml.Office.Drawing.NonVisualGroupDrawingShapeProperties()),
                                                new OfficeOpenXml.Office.Drawing.GroupShapeProperties());

            // ***** good case ******
            var actual = O14Validator.Validate(element);
            await Assert.That(actual).IsEmpty();
        }

        /// <summary>
        /// ExpectedExceptionOnValidate1Test.
        /// </summary>
        [Test]
        public void ExpectedExceptionOnValidate1Test() => Assert.ThrowsExactly<InvalidOperationException>(() =>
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
        public void ExpectedExceptionOnValidate2Test() => Assert.ThrowsExactly<InvalidOperationException>(() =>
                                                                   {
                                                                       var o14Element = new StartBorder();
                                                                       var actual = O12Validator.Validate(o14Element);
                                                                   });

        /// <summary>
        /// A test for the O14 schema constraint data.
        /// </summary>
        [Test]
        public async Task O14SchemaConstraintDataTest()
        {
            var log = new ValidationLog();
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

            var borders = new TableBorders();
            borders.TopBorder = new Wordprocessing.TopBorder
            {
                Val = BorderValues.Apples
            };

            log.Validate(O12Validator, borders);

            // add an O14 child
            borders.StartBorder = new StartBorder
            {
                Val = BorderValues.ArchedScallops
            };
            log.Validate(O12Validator, borders);

            // should report error in O12

            // should not report error in O14
            log.Validate(O14Validator, borders);

            borders.RightBorder = new Wordprocessing.RightBorder
            {
                Val = BorderValues.BabyPacifier
            };

            log.Validate(O12Validator, borders);

            // should report error in O12

            // should not report error in O14
            log.Validate(O14Validator, borders);

            borders.EndBorder = new EndBorder
            {
                Val = BorderValues.Cabins
            };

            log.Validate(O12Validator, borders);

            // should report error in O12

            // should not report error in O14
            log.Validate(O14Validator, borders);

            // remove a required attribute from the O14 element.
            borders.EndBorder.Val = null;

            // should report attribute error in O14
            log.Validate(O14Validator, borders);

            await Verify(log.ToString());
        }

        /// <summary>
        /// Test merged Enum validation.
        /// </summary>
        [Test]
        public async Task EnumValidationO14SupportTest()
        {
            var log = new ValidationLog();
            var element = new Wordprocessing.LeftBorder();

            // ***** good case ******

            // the following values are valid in both Office2007 and Office2010.
            element.Val = BorderValues.Apples;
            var actual = log.Validate(O12Validator, element);

            actual = log.Validate(O14Validator, element);

            element.Val = BorderValues.BabyPacifier;
            actual = log.Validate(O12Validator, element);

            actual = log.Validate(O14Validator, element);

            element.Val = BorderValues.Cabins;
            actual = log.Validate(O12Validator, element);

            actual = log.Validate(O14Validator, element);

            element.Val = BorderValues.DashDotStroked;
            actual = log.Validate(O12Validator, element);

            actual = log.Validate(O14Validator, element);

            element.Val = BorderValues.Earth1;
            actual = log.Validate(O12Validator, element);

            actual = log.Validate(O14Validator, element);

            element.Val = BorderValues.Fans;
            actual = log.Validate(O12Validator, element);

            actual = log.Validate(O14Validator, element);

            // ***** error case ******

            // following are invalid for both Office2007 and Office2010
            element.Val.InnerText = string.Empty;
            actual = log.Validate(O12Validator, element);

            actual = log.Validate(O14Validator, element);

            element.Val.InnerText = "Noo";
            actual = log.Validate(O12Validator, element);

            actual = log.Validate(O14Validator, element);

            // Invalid character case.
            element.Val.InnerText = "Dashed"; // the correct value is "dashed"
            actual = log.Validate(O12Validator, element);

            actual = log.Validate(O14Validator, element);

            //// assign a value which is valid in Office2010, but not in Office2007
            element.Val = BorderValues.TriangleCircle1;

            // should report error in O12 validator.
            // In M5, the enum is also available in O12
            actual = log.Validate(O12Validator, element);

            // Assert.Equal(ValidationErrorType.Schema, actual.First().ErrorType);
            // Assert.Equal("Sch_AttributeValueDataTypeDetailed", actual.First().Id);
            // Assert.Equal("/w:left[1]", actual.First().Path.XPath);
            // Assert.True(actual.First().Description.EndsWith(" The Enumeration constraint failed."));

            // should not report error in O14 validator.
            actual = log.Validate(O14Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// Test new Office2010 new added attributes validation.
        /// </summary>
        [Test]
        public async Task AttributeValidationO14SupportTest()
        {
            var log = new ValidationLog();
            var element = new Indentation();

            // ***** good case ******

            // the following attributes are valid in both Office2007 and Office2010.
            element.Left = "10";
            log.Validate(O12Validator, element);

            log.Validate(O14Validator, element);

            element.Right = "20";
            log.Validate(O12Validator, element);

            log.Validate(O14Validator, element);

            // ***** error case ******

            // following are invalid for both Office2007 and Office2010
            element.SetAttribute(new OpenXmlAttribute("foo", "bar", "http://foo", "egg"));
            log.Validate(O12Validator, element);

            log.Validate(O14Validator, element);
            element.RemoveAttribute("bar", "http://foo");

            // The w:start only valid in Office2010.
            element.Start = "10";

            // should report error in Office2007 validator.
            log.Validate(O12Validator, element);

            // should NOT report error in Office2010 validator.
            log.Validate(O14Validator, element);

            // The w:start only valid in Office2010.
            // Also set the value to error.
            element.Start.InnerText = "Foo";

            // should report Sch_UndeclaredAttribute error in Office2007 validator.
            log.Validate(O12Validator, element);

            // should report Sch_AttributeUnionFailedEx error in Office2010 validator.
            log.Validate(O14Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// Test changed value type for attribute in O14.
        /// </summary>
        [Test]
        public async Task ChangedAttributeValueTypeValidationO14SupportTest()
        {
            var log = new ValidationLog();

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
            log.Validate(O12Validator, element);

            log.Validate(O14Validator, element);

            // ***** error case ******

            // following are invalid for both Office2007 and Office2010
            element.Percent = "foo";
            log.Validate(O12Validator, element);

            log.Validate(O14Validator, element);

            // A valid value for Office2010 but is invalid for Office2007.
            element.Percent = "10%";

            // should report error in Office2007 validator.
            log.Validate(O12Validator, element);

            // should NOT report error in Office2010 validator.
            log.Validate(O14Validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// Test new Office2010 new added attributes / elements validation.
        /// </summary>
        [Test]
        public async Task SchemaValidationO14SupportTest2()
        {
            var log = new ValidationLog();
            var element = new TableLook();
            var tblPr = new Wordprocessing.TableProperties(element);

            // ***** good case ******

            // the following attributes are valid in both Office2007 and Office2010.
            element.Val = "FF00";
            var actual = log.Validate(O12Validator, tblPr);

            actual = log.Validate(O14Validator, tblPr);

            //// ***** error case ******

            //// following are invalid for both Office2007 and Office2010
            element.SetAttribute(new OpenXmlAttribute("foo", "bar", "http://foo", "egg"));
            actual = log.Validate(O12Validator, tblPr);

            actual = log.Validate(O14Validator, tblPr);
            element.RemoveAttribute("bar", "http://foo");

            // The w:firstRow only valid in Office2010.
            element.FirstRow = true;

            // should report error in Office2007 validator.
            actual = log.Validate(O12Validator, tblPr);

            // should NOT report error in Office2010 validator.
            actual = log.Validate(O14Validator, element);

            // ***** good case ******
            var compat = new Compatibility();

            compat.AdjustLineHeightInTable = new AdjustLineHeightInTable();
            actual = log.Validate(O12Validator, compat);

            actual = log.Validate(O14Validator, compat);

            //// ***** error case ******

            // The CompatibilitySetting only valid in Office2010.
            var o14element = compat.AppendChild(new CompatibilitySetting
            {
                Name = CompatSettingNameValues.CompatibilityMode,
                Uri = "foo",
                Val = "12"
            });
            actual = log.Validate(O12Validator, compat);

            // should report error in O12
            // In M5, it is also avalilabe in O12, so disable this block

            // Assert.Same(compat, actual.First().Node);
            // Assert.Same(o14element, actual.First().RelatedNode);
            // Assert.Equal(ValidationErrorType.Schema, actual.First().ErrorType);
            // Assert.Equal("Sch_UnexpectedElementContentExpectingComplex", actual.First().Id);

            // should not report error in O14
            actual = log.Validate(O14Validator, compat);

            // append
            var errorElement = compat.AppendChild(new CachedColumnBalance());

            actual = log.Validate(O12Validator, compat);

            // should report error in O12

            // should report error in O14 because the last element is our of order.
            actual = log.Validate(O14Validator, compat);

            await Verify(log.ToString());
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
            var p = element.Body.FirstChild as Wordprocessing.Paragraph;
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
            p = element.Body.FirstChild as Wordprocessing.Paragraph;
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
                using (var wordTestDocument = WordprocessingDocument.Open(stream, false, new OpenSettings
                       {
                           MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2010)
                       }))
                {
                    IEnumerable<ValidationErrorInfo> actual;

                    // Office2010
                    actual = O14Validator.Validate(wordTestDocument);
                    await Assert.That(actual).HasSingleItem(); // The value 'actual' should contain one validation error for 'doNotEmbedSmartTags' in the test document.

                    // the following line should throw exception.
                    Assert.ThrowsExactly<InvalidOperationException>(() =>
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
            using (var wordTestDocument = WordprocessingDocument.Open(stream, false, new OpenSettings
                   {
                       MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2007)
                   }))
            {
                var actual = O12Validator.Validate(wordTestDocument.MainDocumentPart);
                await Assert.That(actual).IsEmpty();

                Assert.ThrowsExactly<InvalidOperationException>(() => O14Validator.Validate(wordTestDocument.MainDocumentPart));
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
