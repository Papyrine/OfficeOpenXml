// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Wordprocessing;
using System;
using System.Globalization;

#pragma warning disable CS8981
using M = DocumentFormat.OpenXml.Math;
using xvml = DocumentFormat.OpenXml.Vml.Spreadsheet;
#pragma warning restore CS8981

namespace DocumentFormat.OpenXml.Tests
{
    /// <summary>
    /// This is a test class for BooleanValueTest and is intended
    /// to contain all BooleanValueTest Unit Tests
    /// </summary>
    public class OpenXmlSimpleValueTest2
    {
        /// <summary>
        /// A test for BooleanValue Constructor
        /// </summary>
        [Test]
        public async Task BooleanValueTest()
        {
            // xsd:boolean is enum in W3C XSD 1.1 Part 2: Data types  - 'true' | 'false' | '1' | '0'
            var target = new BooleanValue();
            await Assert.That(target.HasValue).IsFalse(); // default has no value.

            target.InnerText = "1";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsTrue();
            await Assert.That((bool)target).IsTrue();

            target.InnerText = "0";
            await Assert.That(target.Value).IsFalse();
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That((bool)target).IsFalse();

            target.InnerText = "true";
            await Assert.That(target.Value).IsTrue();
            await Assert.That(target.HasValue).IsTrue();

            target.InnerText = "false";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsFalse();

            target.Value = true;
            await Assert.That(target.InnerText).IsEqualTo("1");

            target.Value = false;
            await Assert.That(target.ToString()).IsEqualTo("0");

            target = true;
            await Assert.That(target.Value).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo("1");

            target = false;
            await Assert.That(target.Value).IsFalse();
            await Assert.That(target.ToString()).IsEqualTo("0");
        }

        [Test]
        public async Task EnumValueOutOfRangeTest()
        {
            var value = new M.BooleanValues("somevalue");
            await Assert.That(((IEnumValue)value).IsValid).IsFalse();

            Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => new EnumValue<M.BooleanValues>(value));

            var onOffEnum = new EnumValue<M.BooleanValues>();
            Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => onOffEnum.Value = value);
        }

        /// <summary>
        /// A test for EnumValue
        /// </summary>
        [Test]
        public async Task EnumValueTest()
        {
            var onoffEnum = new EnumValue<M.BooleanValues>();
            await Assert.That(onoffEnum.HasValue).IsFalse();
            await Assert.That(onoffEnum.InnerText).IsNull();
            await Assert.That(onoffEnum.ToString()).IsNull();

            onoffEnum.InnerText = "error value";
            await Assert.That(onoffEnum.HasValue).IsFalse();
            await Assert.That(onoffEnum.InnerText).IsEqualTo("error value");
            await Assert.That(onoffEnum.ToString()).IsEqualTo("error value");

            onoffEnum.InnerText = string.Empty;
            await Assert.That(onoffEnum.HasValue).IsFalse();
            await Assert.That(onoffEnum.InnerText).IsEqualTo(string.Empty);
            await Assert.That(onoffEnum.ToString()).IsEqualTo(string.Empty);

            onoffEnum.InnerText = "on";
            await Assert.That(onoffEnum.HasValue).IsTrue();
            await Assert.That(onoffEnum.InnerText).IsEqualTo("on");
            await Assert.That(onoffEnum.Value).IsEqualTo(M.BooleanValues.On);
            await Assert.That((M.BooleanValues)onoffEnum).IsEqualTo(M.BooleanValues.On);
            await Assert.That(onoffEnum.ToString()).IsEqualTo("on");

            var newEnum = new EnumValue<M.BooleanValues>(onoffEnum);
            await Assert.That(newEnum.HasValue).IsTrue();

            newEnum.Value = M.BooleanValues.Off;
            await Assert.That(newEnum.HasValue).IsTrue();
            await Assert.That(newEnum.InnerText).IsEqualTo("off");
            await Assert.That(newEnum.Value).IsEqualTo(M.BooleanValues.Off);
            await Assert.That((M.BooleanValues)newEnum).IsEqualTo(M.BooleanValues.Off);
            await Assert.That(newEnum.ToString()).IsEqualTo("off");

            // the onoffEnum should not be changed.
            await Assert.That(onoffEnum.HasValue).IsTrue();
            await Assert.That(onoffEnum.InnerText).IsEqualTo("on");
            await Assert.That(onoffEnum.Value).IsEqualTo(M.BooleanValues.On);
            await Assert.That((M.BooleanValues)onoffEnum).IsEqualTo(M.BooleanValues.On);
            await Assert.That(onoffEnum.ToString()).IsEqualTo("on");

            // test special case - the enum can be empty string ""
            var truefalseEmpty = new EnumValue<xvml.BooleanEntryWithBlankValues>(xvml.BooleanEntryWithBlankValues.Empty);
            await Assert.That(truefalseEmpty.HasValue).IsTrue();
            await Assert.That(truefalseEmpty.InnerText).IsEqualTo(string.Empty);
            await Assert.That(truefalseEmpty.Value).IsEqualTo(xvml.BooleanEntryWithBlankValues.Empty);
            await Assert.That((xvml.BooleanEntryWithBlankValues)truefalseEmpty).IsEqualTo(xvml.BooleanEntryWithBlankValues.Empty);
            await Assert.That(truefalseEmpty.ToString()).IsEqualTo(string.Empty);

            truefalseEmpty = xvml.BooleanEntryWithBlankValues.T;
            await Assert.That(truefalseEmpty.HasValue).IsTrue();
            await Assert.That(truefalseEmpty.InnerText).IsEqualTo("t");
            await Assert.That(truefalseEmpty.Value).IsEqualTo(xvml.BooleanEntryWithBlankValues.T);
            await Assert.That((xvml.BooleanEntryWithBlankValues)truefalseEmpty).IsEqualTo(xvml.BooleanEntryWithBlankValues.T);
            await Assert.That(truefalseEmpty.ToString()).IsEqualTo("t");

            truefalseEmpty.InnerText = string.Empty;
            await Assert.That(truefalseEmpty.HasValue).IsTrue();
            await Assert.That(truefalseEmpty.InnerText).IsEqualTo(string.Empty);
            await Assert.That(truefalseEmpty.Value).IsEqualTo(xvml.BooleanEntryWithBlankValues.Empty);
            await Assert.That((xvml.BooleanEntryWithBlankValues)truefalseEmpty).IsEqualTo(xvml.BooleanEntryWithBlankValues.Empty);
            await Assert.That(truefalseEmpty.ToString()).IsEqualTo(string.Empty);

            // Clone constructor for EnumValue
            var validValue0 = HeaderFooterValues.Default;
            var objA = new EnumValue<HeaderFooterValues>(validValue0);
            var objB = new EnumValue<HeaderFooterValues>(objA);
            await Assert.That(objA.HasValue).IsTrue();
            await Assert.That(objB.HasValue).IsTrue();
            await Assert.That(objA.InnerText).IsEqualTo("default");
            await Assert.That(objB.InnerText).IsEqualTo("default");

            // Clone() for EnumValue.
            objA = new EnumValue<HeaderFooterValues>(validValue0);
            objB = (EnumValue<HeaderFooterValues>)objA.Clone();
            await Assert.That(objA.HasValue).IsTrue();
            await Assert.That(objB.HasValue).IsTrue();
            await Assert.That(objA.InnerText).IsEqualTo("default");
            await Assert.That(objB.InnerText).IsEqualTo("default");
        }

        /// <summary>
        /// A test for StringValue
        /// </summary>
        [Test]
        public async Task StringValueTest()
        {
            StringValue target = null;

            await Assert.That((string)target).IsNull();

            target = new StringValue();
            await Assert.That(target.HasValue).IsFalse();
            await Assert.That((string)target).IsNull();
            await Assert.That(target.Value).IsNull();
            await Assert.That(target.InnerText).IsNull();

            target.InnerText = string.Empty;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(string.Empty);
            await Assert.That((string)target).IsEqualTo(string.Empty);
            await Assert.That(target.ToString()).IsEqualTo(string.Empty);

            target = "test";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo("test");
            await Assert.That(target.InnerText).IsEqualTo("test");
            await Assert.That((string)target).IsEqualTo("test");
            await Assert.That(target.ToString()).IsEqualTo("test");
        }

        /// <summary>
        /// A test for DateTimeValue
        /// </summary>
        [Test]
        public async Task DateTimeValueTest()
        {
            var utcTime = "2008-07-17T16:11:10.518Z";

            // System.Globalization.CultureInfo cultureInfo = System.Globalization.CultureInfo.GetCultureInfo("zh-CN");
            var dateTime = System.Xml.XmlConvert.ToDateTime(utcTime, System.Xml.XmlDateTimeSerializationMode.Utc);

            var target = new DateTimeValue(dateTime);

            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo(utcTime);

            target = new DateTimeValue();
            target.InnerText = utcTime;

            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(dateTime);
        }

        /// <summary>
        /// A test for DateTimeValue
        /// </summary>
        [Test]
        public async Task DoubleValueTest()
        {
            var target = new DoubleValue();
            target.InnerText = "NaN";

            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(double.NaN);
            await Assert.That(target.InnerText).IsEqualTo("NaN");
            await Assert.That(target.InnerText).IsEqualTo("NaN");

            target.InnerText = "INF";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(double.PositiveInfinity);
            await Assert.That(target.InnerText).IsEqualTo("INF");
            await Assert.That(target.InnerText).IsEqualTo("INF");

            target.InnerText = "-INF";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(double.NegativeInfinity);
            await Assert.That(target.InnerText).IsEqualTo("-INF");
            await Assert.That(target.InnerText).IsEqualTo("-INF");

            target.InnerText = "Infinity";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(double.PositiveInfinity);
            await Assert.That(target.InnerText).IsEqualTo("Infinity");
            await Assert.That(target.InnerText).IsEqualTo("Infinity");

            target.InnerText = "-Infinity";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(double.NegativeInfinity);
            await Assert.That(target.InnerText).IsEqualTo("-Infinity");
            await Assert.That(target.InnerText).IsEqualTo("-Infinity");

            target.InnerText = "765.43211234E11";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(765.43211234E11);

            target.InnerText = "7E7";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(7E7);
            await Assert.That(target.InnerText).IsEqualTo("7E7");
            await Assert.That(target.InnerText).IsEqualTo("7E7");

            target.InnerText = "1.0";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(1.0);
            await Assert.That(target.InnerText).IsEqualTo("1.0");
            await Assert.That(target.InnerText).IsEqualTo("1.0");

            target.Value = 1.0;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo(1.0.ToString());

            target.Value = 7E7;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo(7E7.ToString());

            target.Value = 765.43211234E11;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo(765.43211234E11.ToString());

            target.Value = double.NaN;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo("NaN");
            await Assert.That(target.InnerText).IsEqualTo("NaN");

            target.Value = double.PositiveInfinity;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo("INF");
            await Assert.That(target.InnerText).IsEqualTo("INF");

            target.Value = double.NegativeInfinity;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo("-INF");
            await Assert.That(target.InnerText).IsEqualTo("-INF");

            target = new DoubleValue(double.NaN);
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo("NaN");
            await Assert.That(target.InnerText).IsEqualTo("NaN");

            target.InnerText = "0.0";
            await Assert.That(target.Value).IsEqualTo(0.0);
            await Assert.That(target.InnerText).IsEqualTo("0.0");

            target.InnerText = "-0.0";
            await Assert.That(target.Value).IsEqualTo(0.0);
            await Assert.That(target.InnerText).IsEqualTo("-0.0");
        }

        /// <summary>
        /// A test for DateTimeValue
        /// </summary>
        [Test]
        public async Task SingleValueTest()
        {
            var target = new SingleValue();
            target.InnerText = "NaN";

            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(float.NaN);

            target.InnerText = "INF";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(float.PositiveInfinity);

            target.InnerText = "-INF";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(float.NegativeInfinity);

            target.InnerText = "765.43211234E11";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(765.43211234E11F);

            target.InnerText = "7E7";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(7E7F);

            target.InnerText = "1.0";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsEqualTo(1.0F);

            target.Value = 1.0F;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo(1.0F.ToString(CultureInfo.InvariantCulture));

            target.Value = 7E7F;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo(7E7F.ToString(CultureInfo.InvariantCulture));

            target.Value = 765.43211234E11F;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo(765.43211234E11F.ToString(CultureInfo.InvariantCulture));

            target.Value = float.NaN;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo("NaN");

            target.Value = float.PositiveInfinity;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo("INF");

            target.Value = float.NegativeInfinity;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.InnerText).IsEqualTo("-INF");
        }

        /// <summary>
        /// A test for TrueFalseValue
        /// </summary>
        [Test]
        public async Task TrueFalseValueTest()
        {
            var target = new TrueFalseValue();

            await Assert.That(target.HasValue).IsFalse();

            target.InnerText = "true";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsTrue();
            await Assert.That((bool)target).IsTrue();

            target.InnerText = "false";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsFalse();
            await Assert.That((bool)target).IsFalse();

            target.InnerText = "t";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsTrue();
            await Assert.That((bool)target).IsTrue();

            target.InnerText = "f";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsFalse();
            await Assert.That((bool)target).IsFalse();

            target.InnerText = "invalid";
            await Assert.That(target.HasValue).IsFalse();
            try
            {
                var v = target.Value;
                Assert.Fail("FormatException is not thrown.");
            }
            catch (FormatException)
            {
            }

            target.Value = true;
            await Assert.That(target.InnerText).IsEqualTo("true");

            target.Value = false;
            await Assert.That(target.InnerText).IsEqualTo("false");

            target = true;
            await Assert.That(target.InnerText).IsEqualTo("true");

            target = false;
            await Assert.That(target.InnerText).IsEqualTo("false");

            var target2 = new TrueFalseValue(true);
            await Assert.That(target2.HasValue).IsTrue();
            await Assert.That(target2.Value).IsTrue();

            var target3 = new TrueFalseValue(false);
            await Assert.That(target3.HasValue).IsTrue();
            await Assert.That(target3.Value).IsFalse();

            var target4 = new TrueFalseValue(target2);
            await Assert.That(target4.HasValue).IsTrue();
            await Assert.That(target4.Value).IsTrue();

            var target5 = new TrueFalseValue(target3);
            await Assert.That(target5.Value).IsFalse();

            var target6 = target5.Clone() as TrueFalseValue;
            await Assert.That((bool)target6).IsFalse();
        }

        /// <summary>
        /// A test for TrueFalseBlankValue
        /// </summary>
        [Test]
        public async Task TrueFalseBlankValueTest()
        {
            var target = new TrueFalseBlankValue();

            await Assert.That(target.HasValue).IsFalse();

            target.InnerText = "true";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsTrue();
            await Assert.That((bool)target).IsTrue();

            target.InnerText = "false";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsFalse();
            await Assert.That((bool)target).IsFalse();

            target.InnerText = "t";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsTrue();
            await Assert.That((bool)target).IsTrue();

            target.InnerText = "f";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsFalse();
            await Assert.That((bool)target).IsFalse();

            target.InnerText = string.Empty;
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsFalse();
            await Assert.That((bool)target).IsFalse();

            target.InnerText = "invalid";
            await Assert.That(target.HasValue).IsFalse();
            try
            {
                var v = target.Value;
                Assert.Fail("FormatException is not thrown.");
            }
            catch (FormatException)
            {
            }

            target.Value = true;
            await Assert.That(target.InnerText).IsEqualTo("true");

            target.Value = false;
            await Assert.That(target.InnerText).IsEqualTo("false");

            target = true;
            await Assert.That(target.InnerText).IsEqualTo("true");

            target = false;
            await Assert.That(target.InnerText).IsEqualTo("false");

            var target2 = new TrueFalseBlankValue(true);
            await Assert.That(target2.HasValue).IsTrue();
            await Assert.That(target2.Value).IsTrue();

            var target3 = new TrueFalseBlankValue(false);
            await Assert.That(target3.HasValue).IsTrue();
            await Assert.That(target3.Value).IsFalse();

            var target4 = new TrueFalseBlankValue(target2);
            await Assert.That(target4.HasValue).IsTrue();
            await Assert.That(target4.Value).IsTrue();

            var target5 = new TrueFalseBlankValue(target3);
            await Assert.That(target5.Value).IsFalse();
        }

        /// <summary>
        /// A test for OnOffValue
        /// </summary>
        [Test]
        public async Task OnOffValueTest()
        {
            var target = new OnOffValue();

            await Assert.That(target.HasValue).IsFalse();

            target.InnerText = "true";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsTrue();
            await Assert.That((bool)target).IsTrue();

            target.InnerText = "false";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsFalse();
            await Assert.That((bool)target).IsFalse();

            target.InnerText = "on";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsTrue();
            await Assert.That((bool)target).IsTrue();

            target.InnerText = "off";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsFalse();
            await Assert.That((bool)target).IsFalse();

            target.InnerText = "1";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsTrue();
            await Assert.That((bool)target).IsTrue();

            target.InnerText = "0";
            await Assert.That(target.HasValue).IsTrue();
            await Assert.That(target.Value).IsFalse();
            await Assert.That((bool)target).IsFalse();

            target.InnerText = "invalid";
            await Assert.That(target.HasValue).IsFalse();
            try
            {
                var v = target.Value;
                Assert.Fail("FormatException is not thrown.");
            }
            catch (FormatException)
            {
            }

            target.Value = true;
            await Assert.That(target.InnerText).IsEqualTo("true");

            target.Value = false;
            await Assert.That(target.InnerText).IsEqualTo("false");

            target = true;
            await Assert.That(target.InnerText).IsEqualTo("true");

            target = false;
            await Assert.That(target.InnerText).IsEqualTo("false");

            var target2 = new OnOffValue(true);
            await Assert.That(target2.HasValue).IsTrue();
            await Assert.That(target2.Value).IsTrue();

            var target3 = new OnOffValue(false);
            await Assert.That(target3.HasValue).IsTrue();
            await Assert.That(target3.Value).IsFalse();

            var target4 = new OnOffValue(target2);
            await Assert.That(target4.HasValue).IsTrue();
            await Assert.That(target4.Value).IsTrue();

            var target5 = new OnOffValue(target3);
            await Assert.That(target5.Value).IsFalse();
        }

        /// <summary>
        /// A test to check if CodeGen applys TrueFalseValue, TrueFalseBlankValue, and OnOffValue correctly.
        /// </summary>
        [Test]
        public async Task OnOffValueApplicationTest()
        {
            var b = new Bold();
            b.Val = true;
            await Assert.That((bool)b.Val).IsTrue();
            b.Val.InnerText = "off";
            await Assert.That((bool)b.Val).IsFalse();

            var sd =
                new DocumentFormat.OpenXml.Vml.Office.ShapeDefaults();
            sd.BeFilled = true;
            await Assert.That((bool)sd.BeFilled).IsTrue();
            sd.BeFilled.InnerText = "f";
            await Assert.That((bool)sd.BeFilled).IsFalse();

            var h = new DocumentFormat.OpenXml.Vml.ShapeHandle();
            h.Switch = true;
            await Assert.That((bool)h.Switch).IsTrue();
            h.Switch.InnerText = string.Empty;
            await Assert.That((bool)h.Switch).IsFalse();

            var p = new DocumentFormat.OpenXml.Vml.Office.Proxy();
            p.Start = true;
            await Assert.That((bool)p.Start).IsTrue();
            p.Start.InnerText = "false";
            await Assert.That((bool)p.Start).IsFalse();
        }

        /// <summary>
        /// A test for implicit(explicit) operators of those OpenXmlSimpleType classes.
        /// </summary>
        [Test]
        public async Task OpenXmlSimpleTypeConverterTest()
        {
            // 1. Base64BinaryValue
            var base64 = new Base64BinaryValue();
            base64 = "AA3322";
            await Assert.That((string)base64).IsEqualTo("AA3322");
            await Assert.That(base64.Value).IsEqualTo("AA3322");
            base64 = Base64BinaryValue.FromString("1234");
            await Assert.That(base64.ToString()).IsEqualTo("1234");
            await Assert.That(Base64BinaryValue.ToString(base64)).IsEqualTo("1234");

            // 2. BooleanValue
            var booleanValue = new BooleanValue();
            booleanValue = true;
            await Assert.That((bool)booleanValue).IsTrue();
            await Assert.That(booleanValue.Value).IsTrue();
            booleanValue = BooleanValue.FromBoolean(false);
            await Assert.That((bool)booleanValue).IsFalse();
            await Assert.That(BooleanValue.ToBoolean(booleanValue)).IsFalse();

            // 3. ByteValue
            var byteValue = new ByteValue();
            byte bt = 1;
            byteValue = bt;
            await Assert.That(byteValue.Value).IsEqualTo(bt);
            await Assert.That(byteValue.Value).IsEqualTo(bt);
            bt = 2;
            byteValue = ByteValue.FromByte(bt);
            await Assert.That(ByteValue.ToByte(byteValue)).IsEqualTo(bt);

            // 4. DateTimeValue
            var dtValue = new DateTimeValue();
            var dt = DateTime.Now;
            dtValue = dt;
            await Assert.That(dt).IsEqualTo(dtValue);
            dt = DateTime.Now.AddDays(1);
            dtValue = DateTimeValue.FromDateTime(dt);
            await Assert.That(dtValue.Value).IsEqualTo(dt);
            await Assert.That(DateTimeValue.ToDateTime(dt)).IsEqualTo(dt);

            // 5. DecimalValue
            var decimalValue = new DecimalValue();
            decimal dcm = 10;
            decimalValue = dcm;
            await Assert.That(decimalValue.Value).IsEqualTo(dcm);
            decimalValue = DecimalValue.FromDecimal(20);
            await Assert.That(decimalValue.Value).IsEqualTo(20);
            await Assert.That(DecimalValue.ToDecimal(decimalValue)).IsEqualTo(20);

            // 6. DoubleValue
            var doubleValue = new DoubleValue();
            var dbl = 1.1;
            doubleValue = dbl;
            await Assert.That(doubleValue.Value).IsEqualTo(dbl);
            doubleValue = DoubleValue.FromDouble(2.2);
            await Assert.That(doubleValue.Value).IsEqualTo(2.2);
            await Assert.That(DoubleValue.ToDouble(doubleValue)).IsEqualTo(2.2);

            // 7. HexBinaryValue
            var hexBinaryValue = new HexBinaryValue();
            var hex = "0X99CCFF";
            hexBinaryValue = hex;
            await Assert.That(hex).IsEqualTo(hexBinaryValue);
            hex = "111111";
            hexBinaryValue = HexBinaryValue.FromString(hex);
            await Assert.That(hexBinaryValue.Value).IsEqualTo(hex);
            await Assert.That(HexBinaryValue.ToString(hexBinaryValue)).IsEqualTo(hex);

            // 8. Int16
            var int16Value = new Int16Value();
            short int16 = 16;
            int16Value = int16;
            await Assert.That(int16Value.Value).IsEqualTo(int16);
            int16 = 17;
            int16Value = Int16Value.FromInt16(int16);
            await Assert.That(int16Value.Value).IsEqualTo(int16);
            await Assert.That(Int16Value.ToInt16(int16Value)).IsEqualTo(int16);

            // 9. Int32
            var int32Value = new Int32Value();
            var int32 = 32;
            int32Value = int32;
            await Assert.That(int32Value.Value).IsEqualTo(int32);
            int32 = 33;
            int32Value = Int32Value.FromInt32(int32);
            await Assert.That(int32Value.Value).IsEqualTo(int32);
            await Assert.That(Int32Value.ToInt32(int32Value)).IsEqualTo(int32);

            // 10. Int64
            var int64Value = new Int64Value();
            long int64 = 64;
            int64Value = int64;
            await Assert.That(int64Value.Value).IsEqualTo(int64);
            int64 = 17;
            int64Value = Int64Value.FromInt64(int64);
            await Assert.That(int64Value.Value).IsEqualTo(int64);
            await Assert.That(Int64Value.ToInt64(int64Value)).IsEqualTo(int64);

            // 11. IntegerValue
            var integerValue = new IntegerValue();
            var integer = 64;
            integerValue = integer;
            await Assert.That((IntegerValue)integer).IsEqualTo(integerValue);
            integer = 17;
            integerValue = IntegerValue.FromInt64(integer);
            await Assert.That(integerValue.Value).IsEqualTo(integer);
            await Assert.That(IntegerValue.ToInt64(integerValue)).IsEqualTo(integer);

            // 12. OnOffValue
            var onOffValue = new OnOffValue();
            onOffValue = true;
            await Assert.That((bool)onOffValue).IsTrue();
            onOffValue = OnOffValue.FromBoolean(false);
            await Assert.That(onOffValue.Value).IsFalse();
            await Assert.That(OnOffValue.ToBoolean(onOffValue)).IsFalse();

            // 13. SByteValue
            var sbyteValue = new SByteValue();
            var sbt = sbyte.MaxValue;
            sbyteValue = sbt;
            await Assert.That(sbyteValue.Value).IsEqualTo(sbt);
            sbt = sbyte.MinValue;
            sbyteValue = SByteValue.FromSByte(sbt);
            await Assert.That(sbyteValue.Value).IsEqualTo(sbt);
            await Assert.That(SByteValue.ToSByte(sbt)).IsEqualTo(sbt);

            // 14. SingleValue
            var singleValue = new SingleValue();
            var single = float.MaxValue;
            singleValue = single;
            await Assert.That(singleValue.Value).IsEqualTo(single);
            single = float.NaN;
            singleValue = SingleValue.FromSingle(single);
            await Assert.That(singleValue.Value).IsEqualTo(single);
            await Assert.That(SingleValue.ToSingle(singleValue)).IsEqualTo(single);

            // 15. StringValue
            var stringValue = new StringValue();
            var str = "Ethan";
            stringValue = str;
            await Assert.That(str).IsEqualTo(stringValue);
            str = "Yin";
            stringValue = StringValue.FromString(str);
            await Assert.That(stringValue.Value).IsEqualTo(str);
            await Assert.That(stringValue.ToString()).IsEqualTo(str);
            await Assert.That(StringValue.ToString(stringValue)).IsEqualTo(str);

            // 16. TrueFalseBlankValue
            var tfbValue = new TrueFalseBlankValue();
            tfbValue = true;
            await Assert.That((bool)tfbValue).IsTrue();
            tfbValue = TrueFalseBlankValue.FromBoolean(false);
            await Assert.That(tfbValue.Value).IsFalse();
            await Assert.That(TrueFalseBlankValue.ToBoolean(tfbValue)).IsFalse();

            // 17. TrueFalseValue
            var tfValue = new TrueFalseValue();
            tfValue = true;
            await Assert.That((bool)tfValue).IsTrue();
            tfValue = TrueFalseValue.FromBoolean(false);
            await Assert.That(tfValue.Value).IsFalse();
            await Assert.That(TrueFalseValue.ToBoolean(tfValue)).IsFalse();

            // 18. UInt16Value
            var uint16Value = new UInt16Value();
            var uint16 = ushort.MaxValue;
            uint16Value = uint16;
            await Assert.That(uint16Value.Value).IsEqualTo(uint16);
            uint16 = ushort.MinValue;
            uint16Value = UInt16Value.FromUInt16(uint16);
            await Assert.That(uint16Value.Value).IsEqualTo(uint16);
            await Assert.That(UInt16Value.ToUInt16(uint16Value)).IsEqualTo(uint16);

            // 19. UInt32Value
            var uint32Value = new UInt32Value();
            var uint32 = uint.MaxValue;
            uint32Value = uint32;
            await Assert.That(uint32Value.Value).IsEqualTo(uint32);
            uint32 = uint.MinValue;
            uint32Value = UInt32Value.FromUInt32(uint32);
            await Assert.That(uint32Value.Value).IsEqualTo(uint32);
            await Assert.That(UInt32Value.ToUInt32(uint32Value)).IsEqualTo(uint32);

            // 20. UInt64Value
            var uint64Value = new UInt64Value();
            var uint64 = ulong.MaxValue;
            uint64Value = uint64;
            await Assert.That(uint64Value.Value).IsEqualTo(uint64);
            uint64 = ulong.MinValue;
            uint64Value = UInt64Value.FromUInt64(uint64);
            await Assert.That(uint64Value.Value).IsEqualTo(uint64);
            await Assert.That(UInt64Value.ToUInt64(uint64Value)).IsEqualTo(uint64);
        }

        /// <summary>
        /// A test for signed numbers (ex. "+23") for int, uint, etc.
        /// </summary>
        [Test]
        public async Task Bug520719()
        {
            // the following test should pass without Assert() in debug version.
            var int8 = new SByteValue();
            int8.InnerText = "+10";
            await Assert.That((int) int8.Value).IsEqualTo(10);
            await Assert.That(int8.InnerText).IsEqualTo("+10");

            var int16 = new Int16Value();
            int16.InnerText = "+10";
            await Assert.That((int) int16.Value).IsEqualTo(10);
            await Assert.That(int16.InnerText).IsEqualTo("+10");

            var int32 = new Int32Value();
            int32.InnerText = "+10";
            await Assert.That(int32.Value).IsEqualTo(10);
            await Assert.That(int32.InnerText).IsEqualTo("+10");

            var int64 = new Int64Value();
            int64.InnerText = "+10";
            await Assert.That(int64.Value).IsEqualTo(10);
            await Assert.That(int64.InnerText).IsEqualTo("+10");

            var integer = new IntegerValue();
            integer.InnerText = "+10";
            await Assert.That(integer.Value).IsEqualTo(10);
            await Assert.That(integer.InnerText).IsEqualTo("+10");

            var dec = new DecimalValue();
            dec.InnerText = "+10";
            await Assert.That(dec.Value).IsEqualTo(10);
            await Assert.That(dec.InnerText).IsEqualTo("+10");

            var single = new SingleValue();
            single.InnerText = "+10";
            await Assert.That(single.Value).IsEqualTo(10);
            await Assert.That(single.InnerText).IsEqualTo("+10");

            var dble = new DoubleValue();
            dble.InnerText = "+10";
            await Assert.That(dble.Value).IsEqualTo(10);
            await Assert.That(dble.InnerText).IsEqualTo("+10");
        }
    }
}
