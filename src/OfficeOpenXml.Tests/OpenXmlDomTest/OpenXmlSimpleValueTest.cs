// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Globalization;

namespace OfficeOpenXml.Tests;

// OfficeOpenXml.OpenXmlSimpleValue<T>
//       OfficeOpenXml.BooleanValue
//       OfficeOpenXml.ByteValue
//       OfficeOpenXml.DateTimeValue
//       OfficeOpenXml.DecimalValue
//       OfficeOpenXml.DoubleValue
//       OfficeOpenXml.Int16Value
//       OfficeOpenXml.Int32Value
//       OfficeOpenXml.Int64Value
//       OfficeOpenXml.IntegerValue
//       OfficeOpenXml.SByteValue
//       OfficeOpenXml.SingleValue
//       OfficeOpenXml.UInt16Value
//       OfficeOpenXml.UInt32Value
//       OfficeOpenXml.UInt64Value
public class OpenXmlSimpleValueTest : OpenXmlDomTestBase
{
    [Test]
    public async Task BooleanValueTest()
    {
        var defaultValue = default(bool);
        var maxValue = true;
        var minValue = false;
        var validValue = true;
        var specialValue0 = "0";
        var specialValue1 = "1";
        var invalidValueOn = "On";
        var invalidValueOff = "off";
        var invalidValueTrue = "True";
        var invalidValueFalse = "False";
        var specialValuetrue = "true";
        var specialValuefalse = "false";
        var invalidValue2 = "Invalid 0.1 String!";
        var invalidValue3 = "Invalid 1.0 String!";
        var invalidValue = "Invalid String!";

        var defaultObj = default(BooleanValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new BooleanValue(maxValue), maxValue, maxValue == true ? "1" : "0");

        await SimpleValueValidTest((BooleanValue) new BooleanValue(maxValue).Clone(), maxValue, maxValue == true ? "1" : "0");

        var objA = new BooleanValue
        {
            Value = minValue
        };
        await SimpleValueValidTest(objA, minValue, minValue == true ? "1" : "0");

        var objB = new BooleanValue
        {
            InnerText = minValue.ToString().ToLower() // True -> true, False -> false
        };
        await SimpleValueValidTest(objB, minValue, minValue.ToString().ToLower());

        objB = minValue;
        await SimpleValueValidTest(objB, minValue, minValue == true ? "1" : "0");

        objB = BooleanValue.FromBoolean(validValue);
        await Assert.That(BooleanValue.ToBoolean(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest(new BooleanValue(objA), validValue, validValue == true ? "1" : "0");

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = new()
        {
            InnerText = specialValue0
        };
        await SimpleValueValidTest(objA, false, specialValue0);
        objA.InnerText = specialValue1;
        await SimpleValueValidTest(objA, true, specialValue1);
        objA.InnerText = specialValuefalse;
        await SimpleValueValidTest(objA, false, specialValuefalse);
        objA.InnerText = specialValuetrue;
        await SimpleValueValidTest(objA, true, specialValuetrue);

        objA = null;
        objB = null;
        await Assert.That(() => new BooleanValue(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = defaultValue;
        await Assert.That(() => { val = objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidValueFalse
        };
        await VerifyInvalid(objA, invalidValueFalse);

        objA = new()
        {
            InnerText = invalidValueTrue
        };
        await VerifyInvalid(objA, invalidValueTrue);

        objA = new()
        {
            InnerText = invalidValueOff
        };
        await VerifyInvalid(objA, invalidValueOff);

        objA = new()
        {
            InnerText = invalidValueOn
        };
        await VerifyInvalid(objA, invalidValueOn);

        objA = new()
        {
            InnerText = invalidValue
        };
        await VerifyInvalid(objA, invalidValue);

        objA = new()
        {
            InnerText = invalidValue2
        };
        await VerifyInvalid(objA, invalidValue2);

        objA = new()
        {
            InnerText = invalidValue3
        };
        await VerifyInvalid(objA, invalidValue3);
    }

    [Test]
    public async Task ByteValueTest()
    {
        var defaultValue = default(byte);
        var maxValue = byte.MaxValue;
        var minValue = byte.MinValue;
        byte validValue = 50;
        var invalidValue = "Invalid String!";

        var defaultObj = default(ByteValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new ByteValue(maxValue), maxValue, maxValue.ToString());

        await SimpleValueValidTest((ByteValue) new ByteValue(maxValue).Clone(), maxValue, maxValue.ToString());

        var objA = new ByteValue
        {
            Value = minValue
        };
        await SimpleValueValidTest(objA, minValue, minValue.ToString());

        var objB = new ByteValue
        {
            InnerText = minValue.ToString()
        };
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = minValue;
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = ByteValue.FromByte(validValue);
        await Assert.That(ByteValue.ToByte(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest(new ByteValue(objA), validValue, validValue.ToString());

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        objB = null;
        await Assert.That(() => new ByteValue(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = default(byte);
        await Assert.That(() => { val = objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidValue
        };
        await VerifyInvalid(objA, invalidValue);
    }

    [Test]
    public async Task SByteValueTest()
    {
        var maxValue = sbyte.MaxValue;
        var minValue = sbyte.MinValue;
        sbyte validValue = 50;
        var invalidValue = "Invalid String!";

        var defaultObj = default(SByteValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new SByteValue(maxValue), maxValue, maxValue.ToString());

        await SimpleValueValidTest((SByteValue) new SByteValue(maxValue).Clone(), maxValue, maxValue.ToString());

        var objA = new SByteValue
        {
            Value = minValue
        };
        await SimpleValueValidTest(objA, minValue, minValue.ToString());

        var objB = new SByteValue
        {
            InnerText = minValue.ToString()
        };
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = minValue;
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = SByteValue.FromSByte(validValue);
        await Assert.That(SByteValue.ToSByte(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest(new SByteValue(objA), validValue, validValue.ToString());

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        objB = null;
        await Assert.That(() => new SByteValue(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = default(sbyte);
        await Assert.That(() => { val = objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidValue
        };
        await VerifyInvalid(objA, invalidValue);
    }

    [Test]
    public async Task UInt16ValueTest()
    {
        var defaultValue = default(ushort);
        var maxValue = ushort.MaxValue;
        var minValue = ushort.MinValue;
        ushort validValue = 123;
        var invalidValue = "Invalid String!";

        var expectedText = defaultValue.ToString();
        var defaultObj = default(UInt16Value);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new UInt16Value(maxValue), maxValue, maxValue.ToString());

        await SimpleValueValidTest((UInt16Value) new UInt16Value(maxValue).Clone(), maxValue, maxValue.ToString());

        var objA = new UInt16Value
        {
            Value = minValue
        };
        await SimpleValueValidTest(objA, minValue, minValue.ToString());

        var objB = new UInt16Value
        {
            InnerText = minValue.ToString()
        };
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = minValue;
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = UInt16Value.FromUInt16(validValue);
        await Assert.That(UInt16Value.ToUInt16(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest(new UInt16Value(objA), validValue, validValue.ToString());

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        objB = null;
        await Assert.That(() => new UInt16Value(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = default(ushort);
        await Assert.That(() => { val = objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidValue
        };
        await VerifyInvalid(objA, invalidValue);
    }

    [Test]
    public async Task UInt32ValueTest()
    {
        var defaultValue = default(uint);
        var maxValue = uint.MaxValue;
        var minValue = uint.MinValue;
        uint validValue = 123456;
        var invalidValue = "Invalid String!";

        var expectedText = defaultValue.ToString();
        var defaultObj = default(UInt32Value);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new UInt32Value(maxValue), maxValue, maxValue.ToString());

        await SimpleValueValidTest((UInt32Value) new UInt32Value(maxValue).Clone(), maxValue, maxValue.ToString());

        var objA = new UInt32Value
        {
            Value = minValue
        };
        await SimpleValueValidTest(objA, minValue, minValue.ToString());

        var objB = new UInt32Value
        {
            InnerText = minValue.ToString()
        };
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = minValue;
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = UInt32Value.FromUInt32(validValue);
        await Assert.That(UInt32Value.ToUInt32(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest(new UInt32Value(objA), validValue, validValue.ToString());

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        objB = null;
        await Assert.That(() => new UInt32Value(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = default(uint);
        await Assert.That(() => { val = objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidValue
        };
        await VerifyInvalid(objA, invalidValue);
    }

    [Test]
    public async Task Int32ValueTest()
    {
        var defaultValue = default(int);
        var maxValue = int.MaxValue;
        var minValue = int.MinValue;
        var validValue = 123456;
        var invalidValue = "Invalid String!";

        var expectedText = defaultValue.ToString();
        var defaultObj = default(Int32Value);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new Int32Value(maxValue), maxValue, maxValue.ToString());

        await SimpleValueValidTest((Int32Value) new Int32Value(maxValue).Clone(), maxValue, maxValue.ToString());

        var objA = new Int32Value
        {
            Value = minValue
        };
        await SimpleValueValidTest(objA, minValue, minValue.ToString());

        var objB = new Int32Value
        {
            InnerText = minValue.ToString()
        };
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = minValue;
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = Int32Value.FromInt32(validValue);
        await Assert.That(Int32Value.ToInt32(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest(new Int32Value(objA), validValue, validValue.ToString());

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        objB = null;
        await Assert.That(() => new Int32Value(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = default(int);
        await Assert.That(() => { val = objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidValue
        };
        await VerifyInvalid(objA, invalidValue);
    }

    [Test]
    public async Task UInt64ValueTest()
    {
        var defaultValue = default(ulong);
        var maxValue = ulong.MaxValue;
        var minValue = ulong.MinValue;
        ulong validValue = 123456;
        var invalidValue = "Invalid String!";

        var expectedText = defaultValue.ToString();
        var defaultObj = default(UInt64Value);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new UInt64Value(maxValue), maxValue, maxValue.ToString());

        await SimpleValueValidTest((UInt64Value) new UInt64Value(maxValue).Clone(), maxValue, maxValue.ToString());

        var objA = new UInt64Value
        {
            Value = minValue
        };
        await SimpleValueValidTest(objA, minValue, minValue.ToString());

        var objB = new UInt64Value
        {
            InnerText = minValue.ToString()
        };
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = minValue;
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = UInt64Value.FromUInt64(validValue);
        await Assert.That(UInt64Value.ToUInt64(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest(new UInt64Value(objA), validValue, validValue.ToString());

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        objB = null;
        await Assert.That(() => new UInt64Value(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = default(ulong);
        await Assert.That(() => { val = objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidValue
        };
        await VerifyInvalid(objA, invalidValue);
    }

    [Test]
    public async Task Int64ValueTest()
    {
        var defaultValue = default(long);
        var maxValue = long.MaxValue;
        var minValue = long.MinValue;
        var testValues = new[] { long.MaxValue, long.MinValue, int.MaxValue, int.MinValue, 0 };
        var invalidValue = "Invalid String!";

        var expectedText = defaultValue.ToString();
        var defaultObj = default(Int64Value);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new Int64Value(maxValue), maxValue, maxValue.ToString());

        await SimpleValueValidTest((Int64Value) new Int64Value(maxValue).Clone(), maxValue, maxValue.ToString());

        var objA = new Int64Value
        {
            Value = minValue
        };
        await SimpleValueValidTest(objA, minValue, minValue.ToString());

        var objB = new Int64Value
        {
            InnerText = minValue.ToString()
        };
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = minValue;
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        foreach (var testValue in testValues)
        {
            objB = Int64Value.FromInt64(testValue);
            await Assert.That(Int64Value.ToInt64(objB)).IsEqualTo(testValue);

            objA = new(testValue);
            await SimpleValueValidTest(new Int64Value(objA), testValue, testValue.ToString());

            objA = new(testValue);
            objB = new(testValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new(testValue);
            objB = objA;
            await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");
        }

        objA = null;
        objB = null;
        await Assert.That(() => new Int64Value(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = default(long);
        await Assert.That(() => { val = objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidValue
        };
        await VerifyInvalid(objA, invalidValue);
    }

    [Test]
    public async Task IntegerValueTest()
    {
        var defaultValue = default(long);
        var maxValue = long.MaxValue;
        var minValue = long.MinValue;
        var testValues = new[] { long.MaxValue, long.MinValue, int.MaxValue, int.MinValue, 0 };
        var invalidValue = "Invalid String!";

        var expectedText = defaultValue.ToString();
        var defaultObj = default(IntegerValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new IntegerValue(maxValue), maxValue, maxValue.ToString());

        await SimpleValueValidTest((IntegerValue) new IntegerValue(maxValue).Clone(), maxValue, maxValue.ToString());

        var objA = new IntegerValue
        {
            Value = minValue
        };
        await SimpleValueValidTest(objA, minValue, minValue.ToString());

        var objB = new IntegerValue
        {
            InnerText = minValue.ToString()
        };
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        objB = minValue;
        await SimpleValueValidTest(objB, minValue, minValue.ToString());

        foreach (var testValue in testValues)
        {
            objB = IntegerValue.FromInt64(testValue);
            await Assert.That(IntegerValue.ToInt64(objB)).IsEqualTo(testValue);

            objA = new(testValue);
            await SimpleValueValidTest(new IntegerValue(objA), testValue, testValue.ToString());

            objA = new(testValue);
            objB = new(testValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new(testValue);
            objB = objA;
            await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");
        }

        objA = null;
        objB = null;
        await Assert.That(() => new IntegerValue(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = default(long);
        await Assert.That(() => { val = objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidValue
        };
        await VerifyInvalid(objA, invalidValue);
    }

    [Test]
    public async Task DecimalValueTest()
    {
        var defaultValue = default(decimal);
        var maxValue = decimal.MaxValue;
        var minValue = decimal.MinValue;
        var specialValue1 = decimal.MinusOne;
        var specialValue2 = decimal.One;
        var specialValue3 = decimal.Zero;

        // Decimal validValue = (decimal)(new Random ().Next(0, 10) * (maxValue / 100 - minValue / 100) + minValue / 10);
        var validValue = 123.456M;
        var invalidValue = "Invalid String!";

        var expectedText = defaultValue.ToString(CultureInfo.InvariantCulture);
        var defaultObj = default(DecimalValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new DecimalValue(maxValue), maxValue, maxValue.ToString(CultureInfo.InvariantCulture));

        await SimpleValueValidTest((DecimalValue) new DecimalValue(maxValue).Clone(), maxValue, maxValue.ToString(CultureInfo.InvariantCulture));

        var objA = new DecimalValue
        {
            Value = minValue
        };
        await SimpleValueValidTest(objA, minValue, minValue.ToString(CultureInfo.InvariantCulture));

        var objB = new DecimalValue
        {
            InnerText = minValue.ToString()
        };
        await SimpleValueValidTest(objB, minValue, minValue.ToString(CultureInfo.InvariantCulture));

        objB = minValue;
        await SimpleValueValidTest(objB, minValue, minValue.ToString(CultureInfo.InvariantCulture));

        objB = DecimalValue.FromDecimal(validValue);
        await Assert.That(DecimalValue.ToDecimal(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest(new DecimalValue(objA), validValue, validValue.ToString(CultureInfo.InvariantCulture));

        await SimpleValueValidTest(new DecimalValue(specialValue1), specialValue1, specialValue1.ToString(CultureInfo.InvariantCulture));

        await SimpleValueValidTest(new DecimalValue(specialValue2), specialValue2, specialValue2.ToString(CultureInfo.InvariantCulture));

        await SimpleValueValidTest(new DecimalValue(specialValue3), specialValue3, specialValue3.ToString(CultureInfo.InvariantCulture));

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        objB = null;
        await Assert.That(() => new DecimalValue(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = default(decimal);
        await Assert.That(() => { val = objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidValue
        };
        await VerifyInvalid(objA, invalidValue);
    }

    [Test]
    public async Task SingleValueTest()
    {
        var defaultValue = default(float);
        var maxValue = float.MaxValue;
        var minValue = float.MinValue;
        var validValue = 123.456F;
        var specialEpsilon = float.Epsilon;
        var specialPositiveInfinity = float.PositiveInfinity;
        var specialNegativeInfinity = float.NegativeInfinity;
        var specialNaN = float.NaN;
        const string PositiveInfinity = "INF";
        const string NegativeInfinity = "-INF";
        var specialStringINF = "INF";
        var specialStringNINF = "-INF";
        var specialStringInfinity = "Infinity";
        var specialStringNInfinity = "-Infinity";
        var lowerCaseInfinity = "infinity";
        var lowerCaseNInfinity = "-infinity";
        var invalidStringINF = "Inf";
        var invalidStringNINF = "-Inf";
        var invalidStringValue = "Invalid String!";

        var expectedText = defaultValue.ToString();
        var defaultObj = default(SingleValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new SingleValue(maxValue), maxValue, maxValue.ToString("R", CultureInfo.InvariantCulture));

        await SimpleValueValidTest((SingleValue) new SingleValue(maxValue).Clone(), maxValue, maxValue.ToString("R", CultureInfo.InvariantCulture));

        var objA = new SingleValue
        {
            Value = minValue
        };
        await SimpleValueValidTest(objA, minValue, minValue.ToString("R", CultureInfo.InvariantCulture));

        var objB = new SingleValue
        {
            InnerText = minValue.ToString("R", CultureInfo.InvariantCulture)
        };
        await SimpleValueValidTest(objB, minValue, minValue.ToString("R", CultureInfo.InvariantCulture));

        objB = minValue;
        await SimpleValueValidTest(objB, minValue, minValue.ToString("R", CultureInfo.InvariantCulture));

        objB = SingleValue.FromSingle(validValue);
        await Assert.That(SingleValue.ToSingle(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest(new SingleValue(objA), validValue, validValue.ToString("R", CultureInfo.InvariantCulture));

        await SimpleValueValidTest(new SingleValue(specialEpsilon), specialEpsilon, specialEpsilon.ToString("R", CultureInfo.InvariantCulture));

        await SimpleValueValidTest(new SingleValue(specialPositiveInfinity), specialPositiveInfinity, PositiveInfinity);

        await SimpleValueValidTest(new SingleValue(specialNegativeInfinity), specialNegativeInfinity, NegativeInfinity);

        await SimpleValueValidTest(new SingleValue(specialNaN), specialNaN, specialNaN.ToString("R", CultureInfo.InvariantCulture));

        objA = new()
        {
            InnerText = specialStringINF
        };
        await SimpleValueValidTest(objA, float.PositiveInfinity, specialStringINF);

        objA = new()
        {
            InnerText = specialStringNINF
        };
        await SimpleValueValidTest(objA, float.NegativeInfinity, specialStringNINF);

        objA = new()
        {
            InnerText = specialStringInfinity
        };
        await SimpleValueValidTest(objA, float.PositiveInfinity, specialStringInfinity);

        objA = new()
        {
            InnerText = specialStringNInfinity
        };
        await SimpleValueValidTest(objA, float.NegativeInfinity, specialStringNInfinity);

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        objB = null;
        await Assert.That(() => new SingleValue(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = default(float);
        await Assert.That(() => { val = objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidStringValue
        };
        await VerifyInvalid(objA, invalidStringValue);

        objA = new()
        {
            InnerText = invalidStringINF
        };
        await VerifyInvalid(objA, invalidStringINF);

        objA = new()
        {
            InnerText = invalidStringNINF
        };
        await VerifyInvalid(objA, invalidStringNINF);

        // .NET ignores the case of infinity, but .NET Framework doesn't
        objA = new()
        {
            InnerText = lowerCaseInfinity
        };
#if NET
        await SimpleValueValidTest(objA, float.PositiveInfinity, lowerCaseInfinity);
#else
        await VerifyInvalid(objA, lowerCaseInfinity);
#endif

        objA = new()
        {
            InnerText = lowerCaseNInfinity
        };
#if NET
        await SimpleValueValidTest(objA, float.NegativeInfinity, lowerCaseNInfinity);
#else
        await VerifyInvalid(objA, lowerCaseNInfinity);
#endif
    }

    [Test]
    public async Task DoubleValueTest()
    {
        var defaultValue = default(double);
        var maxValue = double.MaxValue;
        var minValue = double.MinValue;
        var validValue = (double)123.456;
        var specialEpsilon = double.Epsilon;
        var specialPositiveInfinity = double.PositiveInfinity;
        var specialNegativeInfinity = double.NegativeInfinity;
        var specialNaN = double.NaN;
        const string negativeInfinity = "-INF";
        const string positiveInfinity = "INF";
        var specialStringINF = "INF";
        var specialStringNINF = "-INF";
        var specialStringInfinity = "Infinity";
        var specialStringNInfinity = "-Infinity";
        var lowerCaseInfinity = "infinity";
        var lowerCaseNInfinity = "-infinity";
        var invalidStringINF = "Inf";
        var invalidStringNINF = "-Inf";
        var invalidStringValue = "Invalid String!";

        var defaultObj = default(DoubleValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new DoubleValue(maxValue), maxValue, maxValue.ToString("R", CultureInfo.InvariantCulture));

        await SimpleValueValidTest((DoubleValue) new DoubleValue(maxValue).Clone(), maxValue, maxValue.ToString("R", CultureInfo.InvariantCulture));

        var objA = new DoubleValue
        {
            Value = minValue
        };
        await SimpleValueValidTest(objA, minValue, minValue.ToString("R", CultureInfo.InvariantCulture));

        var objB = new DoubleValue
        {
            InnerText = minValue.ToString("R", CultureInfo.InvariantCulture)
        };
        await SimpleValueValidTest(objB, minValue, minValue.ToString("R", CultureInfo.InvariantCulture));

        objB = minValue;
        await SimpleValueValidTest(objB, minValue, minValue.ToString("R", CultureInfo.InvariantCulture));

        objB = DoubleValue.FromDouble(validValue);
        await Assert.That(DoubleValue.ToDouble(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest(new DoubleValue(objA), validValue, validValue.ToString("R", CultureInfo.InvariantCulture));

        await SimpleValueValidTest(new DoubleValue(specialEpsilon), specialEpsilon, specialEpsilon.ToString("R", CultureInfo.InvariantCulture));

        await SimpleValueValidTest(new DoubleValue(specialPositiveInfinity), specialPositiveInfinity, positiveInfinity);

        await SimpleValueValidTest(new DoubleValue(specialNegativeInfinity), specialNegativeInfinity, negativeInfinity);

        await SimpleValueValidTest(new DoubleValue(specialNaN), specialNaN, specialNaN.ToString("R", CultureInfo.InvariantCulture));

        objA = new()
        {
            InnerText = specialStringINF
        };
        await SimpleValueValidTest(objA, double.PositiveInfinity, specialStringINF);

        objA = new()
        {
            InnerText = specialStringNINF
        };
        await SimpleValueValidTest(objA, double.NegativeInfinity, specialStringNINF);

        objA = new()
        {
            InnerText = specialStringInfinity
        };
        await SimpleValueValidTest(objA, double.PositiveInfinity, specialStringInfinity);

        objA = new()
        {
            InnerText = specialStringNInfinity
        };
        await SimpleValueValidTest(objA, double.NegativeInfinity, specialStringNInfinity);

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        objB = null;
        await Assert.That(() => new DoubleValue(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = default(double);
        await Assert.That(() => { val = objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidStringValue
        };
        await VerifyInvalid(objA, invalidStringValue);

        objA = new()
        {
            InnerText = invalidStringINF
        };
        await VerifyInvalid(objA, invalidStringINF);

        objA = new()
        {
            InnerText = invalidStringNINF
        };
        await VerifyInvalid(objA, invalidStringNINF);

        // .NET ignores the case of infinity, but .NET Framework doesn't
        objA = new()
        {
            InnerText = lowerCaseInfinity
        };
#if NET
        await SimpleValueValidTest(objA, double.PositiveInfinity, lowerCaseInfinity);
#else
        await VerifyInvalid(objA, lowerCaseInfinity);
#endif

        objA = new()
        {
            InnerText = lowerCaseNInfinity
        };
#if NET
        await SimpleValueValidTest(objA, double.NegativeInfinity, lowerCaseNInfinity);
#else
        await VerifyInvalid(objA, lowerCaseNInfinity);
#endif
    }

    [Test]
    public async Task DateTimeValueTest()
    {
        var defaultValue = default(DateTime);
        var maxValue = DateTime.MaxValue;
        var minValue = DateTime.MinValue;

        // var ratio = (decimal)new Random ().Next(0, 100) / 100;
        var ratio = 0.5M;
        var validValue = new DateTime((long)((ratio * maxValue.Ticks) + ((1 - ratio) * minValue.Ticks)));
        var invalidValue = DateTime.Now.ToString();

        var datatimePattern = "yyyy'-'MM'-'dd'T'HH':'mm':'ss'.'FFFFFFF";

        var expectedText = defaultValue.ToString();
        var defaultObj = default(DateTimeValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new DateTimeValue(maxValue), maxValue, maxValue.ToString(datatimePattern));

        await SimpleValueValidTest((DateTimeValue) new DateTimeValue(maxValue).Clone(), maxValue, maxValue.ToString(datatimePattern));

        var objA = new DateTimeValue
        {
            Value = minValue
        };
        await SimpleValueValidTest(objA, minValue, minValue.ToString(datatimePattern));

        var objB = new DateTimeValue
        {
            InnerText = minValue.ToString(datatimePattern)
        };
        await SimpleValueValidTest(objB, minValue, minValue.ToString(datatimePattern));

        objB = minValue;
        await SimpleValueValidTest(objB, minValue, minValue.ToString(datatimePattern));

        objB = DateTimeValue.FromDateTime(validValue);
        await Assert.That(DateTimeValue.ToDateTime(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest(new DateTimeValue(objA), validValue, validValue.ToString(datatimePattern));

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        objB = null;
        await Assert.That(() => new DateTimeValue(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = default(DateTime);
        await Assert.That(() => { val = objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidValue
        };
        await VerifyInvalid(objA, invalidValue);
    }

    #region Common Functions

    /// <summary>Text that can't be read is kept, but it isn't a value.</summary>
    internal static async Task VerifyInvalid<T>(OpenXmlSimpleValue<T> value, string text)
        where T : struct
    {
        await Assert.That(value.InnerText).IsEqualTo(text);
        await Assert.That(value.HasValue).IsFalse();
        await Assert.That(() => value.Value).Throws<FormatException>();
    }

    async Task SimpleValueValidTest<T>(OpenXmlSimpleValue<T> oxObj, T expectedValue, string expectedText)
        where T : struct
    {
        var stringValue = oxObj.InnerText;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj.ToString();
        await Assert.That(stringValue).IsEqualTo(expectedText);

        await Assert.That(oxObj.HasValue).IsTrue().Because($"{oxObj.GetType().Name} with valid value has NO value.");
        await Assert.That(oxObj.Value.Equals(expectedValue)).IsTrue().Because($"Property Value {oxObj.Value} does NOT equal to expected {expectedValue}.");

        T val = oxObj;
        await Assert.That(val.Equals(expectedValue)).IsTrue().Because($"{typeof(T).Name} operator result {val} does NOT equal to expected {expectedValue}.");

        val = oxObj;
        await Assert.That(val.Equals(expectedValue)).IsTrue().Because($"{typeof(OpenXmlSimpleValue<T>).Name} operator result {val} does NOT equal to expected {expectedValue}.");
    }

    async Task SimpleValueValidTestNonGeneric(Int32Value oxObj, int expectedValue, string expectedText)
    {
        var stringValue = oxObj.InnerText;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj.ToString();
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        await Assert.That(oxObj.HasValue).IsTrue().Because("Int32Value with valid value has NO value.");
        await Assert.That(oxObj.Value).IsEqualTo(expectedValue);

        int val = oxObj;
        await Assert.That(val).IsEqualTo(expectedValue);

        val = oxObj as OpenXmlSimpleValue<int>;
        await Assert.That(val).IsEqualTo(expectedValue);
    }
    #endregion Common Functions
}
