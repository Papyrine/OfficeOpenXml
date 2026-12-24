// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Globalization;

namespace DocumentFormat.OpenXml.Tests
{
    // DocumentFormat.OpenXml.OpenXmlSimpleValue<T>
    //       DocumentFormat.OpenXml.BooleanValue
    //       DocumentFormat.OpenXml.ByteValue
    //       DocumentFormat.OpenXml.DateTimeValue
    //       DocumentFormat.OpenXml.DecimalValue
    //       DocumentFormat.OpenXml.DoubleValue
    //       DocumentFormat.OpenXml.Int16Value
    //       DocumentFormat.OpenXml.Int32Value
    //       DocumentFormat.OpenXml.Int64Value
    //       DocumentFormat.OpenXml.IntegerValue
    //       DocumentFormat.OpenXml.SByteValue
    //       DocumentFormat.OpenXml.SingleValue
    //       DocumentFormat.OpenXml.UInt16Value
    //       DocumentFormat.OpenXml.UInt32Value
    //       DocumentFormat.OpenXml.UInt64Value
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

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString();
            var defaultObj = default(BooleanValue);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleValueValidTest(new BooleanValue(maxValue), maxValue, maxValue == true ? "1" : "0");

            Console.WriteLine("Constructing with Max value and testing with Clone()...");
            await SimpleValueValidTest(new BooleanValue(maxValue).Clone() as BooleanValue, maxValue, maxValue == true ? "1" : "0");

            Console.WriteLine("Set Value with Min value and testing...");
            var objA = new BooleanValue();
            objA.Value = minValue;
            await SimpleValueValidTest(objA, minValue, minValue == true ? "1" : "0");

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new BooleanValue();
            objB.InnerText = minValue.ToString().ToLower(); // True -> true, False -> false
            await SimpleValueValidTest(objB, minValue, minValue.ToString().ToLower());

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleValueValidTest(objB, minValue, minValue == true ? "1" : "0");

            Console.WriteLine("Explicit bool conversion with value {0} and testing", validValue);
            objB = BooleanValue.FromBoolean(validValue);
            await Assert.That(BooleanValue.ToBoolean(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value...");
            objA = new BooleanValue(validValue);
            await SimpleValueValidTest(new BooleanValue(objA), validValue, validValue == true ? "1" : "0");

            Console.WriteLine("Verifying equality...");
            objA = new BooleanValue(validValue);
            objB = new BooleanValue(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new BooleanValue(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("Setting InnerText as special value and testing...");
            objA = new BooleanValue();
            objA.InnerText = specialValue0;
            await SimpleValueValidTest(objA, false, specialValue0);
            objA.InnerText = specialValue1;
            await SimpleValueValidTest(objA, true, specialValue1);
            objA.InnerText = specialValuefalse;
            await SimpleValueValidTest(objA, false, specialValuefalse);
            objA.InnerText = specialValuetrue;
            await SimpleValueValidTest(objA, true, specialValuetrue);

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new BooleanValue(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            var val = defaultValue;
            await InvalidOperation(objA, val, (a, b) => { b = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValueFalse);
            objA = new BooleanValue();
            objA.InnerText = invalidValueFalse;
            await InvalidOperation(objA, invalidValueFalse, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValueTrue);
            objA = new BooleanValue();
            objA.InnerText = invalidValueTrue;
            await InvalidOperation(objA, invalidValueTrue, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValueOff);
            objA = new BooleanValue();
            objA.InnerText = invalidValueOff;
            await InvalidOperation(objA, invalidValueOff, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValueOn);
            objA = new BooleanValue();
            objA.InnerText = invalidValueOn;
            await InvalidOperation(objA, invalidValueOn, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValue);
            objA = new BooleanValue();
            objA.InnerText = invalidValue;
            await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValue2);
            objA = new BooleanValue();
            objA.InnerText = invalidValue2;
            await InvalidOperation(objA, invalidValue2, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValue3);
            objA = new BooleanValue();
            objA.InnerText = invalidValue3;
            await InvalidOperation(objA, invalidValue3, (a, b) => ActionOfCompare(a, b));
        }

        [Test]
        public async Task ByteValueTest()
        {
            var defaultValue = default(byte);
            var maxValue = byte.MaxValue;
            var minValue = byte.MinValue;
            byte validValue = 50;
            var invalidValue = "Invalid String!";

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString();
            var defaultObj = default(ByteValue);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleValueValidTest(new ByteValue(maxValue), maxValue, maxValue.ToString());

            Console.WriteLine("Constructing with Max value and testing with Clone()...");
            await SimpleValueValidTest(new ByteValue(maxValue).Clone() as ByteValue, maxValue, maxValue.ToString());

            Console.WriteLine("Set Value with Min value and testing...");
            var objA = new ByteValue();
            objA.Value = minValue;
            await SimpleValueValidTest(objA, minValue, minValue.ToString());

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new ByteValue();
            objB.InnerText = minValue.ToString();
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Explicit byte conversion with value {0} and testing", validValue);
            objB = ByteValue.FromByte(validValue);
            await Assert.That(ByteValue.ToByte(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value...");
            objA = new ByteValue(validValue);
            await SimpleValueValidTest(new ByteValue(objA), validValue, validValue.ToString());

            Console.WriteLine("Verifying equality...");
            objA = new ByteValue(validValue);
            objB = new ByteValue(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new ByteValue(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new ByteValue(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            var val = default(byte);
            await InvalidOperation(objA, val, (a, b) => { b = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value...");
            objA = new ByteValue();
            objA.InnerText = invalidValue;
            await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare(a, b));
        }

        [Test]
        public async Task SByteValueTest()
        {
            var defaultValue = default(sbyte);
            var maxValue = sbyte.MaxValue;
            var minValue = sbyte.MinValue;
            sbyte validValue = 50;
            var invalidValue = "Invalid String!";

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString();
            var defaultObj = default(SByteValue);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleValueValidTest(new SByteValue(maxValue), maxValue, maxValue.ToString());

            Console.WriteLine("Constructing with Max value and testing with Clone()...");
            await SimpleValueValidTest(new SByteValue(maxValue).Clone() as SByteValue, maxValue, maxValue.ToString());

            Console.WriteLine("Set Value with Min value and testing...");
            var objA = new SByteValue();
            objA.Value = minValue;
            await SimpleValueValidTest(objA, minValue, minValue.ToString());

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new SByteValue();
            objB.InnerText = minValue.ToString();
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Explicit SByteValue conversion with value {0} and testing", validValue);
            objB = SByteValue.FromSByte(validValue);
            await Assert.That(SByteValue.ToSByte(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value...");
            objA = new SByteValue(validValue);
            await SimpleValueValidTest(new SByteValue(objA), validValue, validValue.ToString());

            Console.WriteLine("Verifying equality...");
            objA = new SByteValue(validValue);
            objB = new SByteValue(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new SByteValue(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new SByteValue(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            var val = default(sbyte);
            await InvalidOperation(objA, val, (a, b) => { b = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value...");
            objA = new SByteValue();
            objA.InnerText = invalidValue;
            await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare(a, b));
        }

        [Test]
        public async Task UInt16ValueTest()
        {
            var defaultValue = default(ushort);
            var maxValue = ushort.MaxValue;
            var minValue = ushort.MinValue;
            ushort validValue = 123;
            var invalidValue = "Invalid String!";

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString();
            var defaultObj = default(UInt16Value);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleValueValidTest(new UInt16Value(maxValue), maxValue, maxValue.ToString());

            Console.WriteLine("Constructing with Max value and testing with Clone()...");
            await SimpleValueValidTest(new UInt16Value(maxValue).Clone() as UInt16Value, maxValue, maxValue.ToString());

            Console.WriteLine("Set Value with Min value and testing...");
            var objA = new UInt16Value();
            objA.Value = minValue;
            await SimpleValueValidTest(objA, minValue, minValue.ToString());

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new UInt16Value();
            objB.InnerText = minValue.ToString();
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Explicit conversion with value {0} and testing", validValue);
            objB = UInt16Value.FromUInt16(validValue);
            await Assert.That(UInt16Value.ToUInt16(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value...");
            objA = new UInt16Value(validValue);
            await SimpleValueValidTest(new UInt16Value(objA), validValue, validValue.ToString());

            Console.WriteLine("Verifying equality...");
            objA = new UInt16Value(validValue);
            objB = new UInt16Value(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new UInt16Value(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new UInt16Value(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            var val = default(ushort);
            await InvalidOperation(objA, val, (a, b) => { b = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value...");
            objA = new UInt16Value();
            objA.InnerText = invalidValue;
            await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare(a, b));
        }

        [Test]
        public async Task UInt32ValueTest()
        {
            var defaultValue = default(uint);
            var maxValue = uint.MaxValue;
            var minValue = uint.MinValue;
            uint validValue = 123456;
            var invalidValue = "Invalid String!";

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString();
            var defaultObj = default(UInt32Value);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleValueValidTest(new UInt32Value(maxValue), maxValue, maxValue.ToString());

            Console.WriteLine("Constructing with Max value and testing with Clone()...");
            await SimpleValueValidTest(new UInt32Value(maxValue).Clone() as UInt32Value, maxValue, maxValue.ToString());

            Console.WriteLine("Set Value with Min value and testing...");
            var objA = new UInt32Value();
            objA.Value = minValue;
            await SimpleValueValidTest(objA, minValue, minValue.ToString());

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new UInt32Value();
            objB.InnerText = minValue.ToString();
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Explicit conversion with value {0} and testing", validValue);
            objB = UInt32Value.FromUInt32(validValue);
            await Assert.That(UInt32Value.ToUInt32(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value...");
            objA = new UInt32Value(validValue);
            await SimpleValueValidTest(new UInt32Value(objA), validValue, validValue.ToString());

            Console.WriteLine("Verifying equality...");
            objA = new UInt32Value(validValue);
            objB = new UInt32Value(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new UInt32Value(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new UInt32Value(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            var val = default(uint);
            await InvalidOperation(objA, val, (a, b) => { b = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value...");
            objA = new UInt32Value();
            objA.InnerText = invalidValue;
            await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare(a, b));
        }

        [Test]
        public async Task Int32ValueTest()
        {
            var defaultValue = default(int);
            var maxValue = int.MaxValue;
            var minValue = int.MinValue;
            var validValue = 123456;
            var invalidValue = "Invalid String!";

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString();
            var defaultObj = default(Int32Value);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleValueValidTest(new Int32Value(maxValue), maxValue, maxValue.ToString());

            Console.WriteLine("Constructing with Max value and testing with Clone()...");
            await SimpleValueValidTest(new Int32Value(maxValue).Clone() as Int32Value, maxValue, maxValue.ToString());

            Console.WriteLine("Set Value with Min value and testing...");
            var objA = new Int32Value();
            objA.Value = minValue;
            await SimpleValueValidTest(objA, minValue, minValue.ToString());

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new Int32Value();
            objB.InnerText = minValue.ToString();
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Explicit conversion with value {0} and testing", validValue);
            objB = Int32Value.FromInt32(validValue);
            await Assert.That(Int32Value.ToInt32(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value...");
            objA = new Int32Value(validValue);
            await SimpleValueValidTest(new Int32Value(objA), validValue, validValue.ToString());

            Console.WriteLine("Verifying equality...");
            objA = new Int32Value(validValue);
            objB = new Int32Value(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new Int32Value(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new Int32Value(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            var val = default(int);
            await InvalidOperation(objA, val, (a, b) => { b = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value...");
            objA = new Int32Value();
            objA.InnerText = invalidValue;
            await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare(a, b));
        }

        [Test]
        public async Task UInt64ValueTest()
        {
            var defaultValue = default(ulong);
            var maxValue = ulong.MaxValue;
            var minValue = ulong.MinValue;
            ulong validValue = 123456;
            var invalidValue = "Invalid String!";

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString();
            var defaultObj = default(UInt64Value);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleValueValidTest(new UInt64Value(maxValue), maxValue, maxValue.ToString());

            Console.WriteLine("Constructing with Max value and testing with Clone()...");
            await SimpleValueValidTest(new UInt64Value(maxValue).Clone() as UInt64Value, maxValue, maxValue.ToString());

            Console.WriteLine("Set Value with Min value and testing...");
            var objA = new UInt64Value();
            objA.Value = minValue;
            await SimpleValueValidTest(objA, minValue, minValue.ToString());

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new UInt64Value();
            objB.InnerText = minValue.ToString();
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Explicit UInt64Value conversion with value {0} and testing", validValue);
            objB = UInt64Value.FromUInt64(validValue);
            await Assert.That(UInt64Value.ToUInt64(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value...");
            objA = new UInt64Value(validValue);
            await SimpleValueValidTest(new UInt64Value(objA), validValue, validValue.ToString());

            Console.WriteLine("Verifying equality...");
            objA = new UInt64Value(validValue);
            objB = new UInt64Value(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new UInt64Value(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new UInt64Value(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            var val = default(ulong);
            await InvalidOperation(objA, val, (a, b) => { b = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value...");
            objA = new UInt64Value();
            objA.InnerText = invalidValue;
            await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare(a, b));
        }

        [Test]
        public async Task Int64ValueTest()
        {
            var defaultValue = default(long);
            var maxValue = long.MaxValue;
            var minValue = long.MinValue;
            var testValues = new long[] { long.MaxValue, long.MinValue, int.MaxValue, int.MinValue, 0 };
            var invalidValue = "Invalid String!";

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString();
            var defaultObj = default(Int64Value);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleValueValidTest(new Int64Value(maxValue), maxValue, maxValue.ToString());

            Console.WriteLine("Constructing with Max value and testing with Clone()...");
            await SimpleValueValidTest(new Int64Value(maxValue).Clone() as Int64Value, maxValue, maxValue.ToString());

            Console.WriteLine("Set Value with Min value and testing...");
            var objA = new Int64Value();
            objA.Value = minValue;
            await SimpleValueValidTest(objA, minValue, minValue.ToString());

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new Int64Value();
            objB.InnerText = minValue.ToString();
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            foreach (var testValue in testValues)
            {
                Console.WriteLine("Explicit conversion with value {0} and testing", testValue);
                objB = Int64Value.FromInt64(testValue);
                await Assert.That(Int64Value.ToInt64(objB)).IsEqualTo(testValue);

                Console.WriteLine("Constructing with another instance with valid value...");
                objA = new Int64Value(testValue);
                await SimpleValueValidTest(new Int64Value(objA), testValue, testValue.ToString());

                Console.WriteLine("Verifying equality...");
                objA = new Int64Value(testValue);
                objB = new Int64Value(testValue);
                await Assert.That(objA.Equals(objB)).IsTrue();

                objA = new Int64Value(testValue);
                objB = objA;
                await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
                await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");
            }

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new Int64Value(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            var val = default(long);
            await InvalidOperation(objA, val, (a, b) => { b = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value...");
            objA = new Int64Value();
            objA.InnerText = invalidValue;
            await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare(a, b));
        }

        [Test]
        public async Task IntegerValueTest()
        {
            var defaultValue = default(long);
            var maxValue = long.MaxValue;
            var minValue = long.MinValue;
            var testValues = new long[] { long.MaxValue, long.MinValue, int.MaxValue, int.MinValue, 0 };
            var invalidValue = "Invalid String!";

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString();
            var defaultObj = default(IntegerValue);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleValueValidTest(new IntegerValue(maxValue), maxValue, maxValue.ToString());

            Console.WriteLine("Constructing with Max value and testing with Clone()...");
            await SimpleValueValidTest(new IntegerValue(maxValue).Clone() as IntegerValue, maxValue, maxValue.ToString());

            Console.WriteLine("Set Value with Min value and testing...");
            var objA = new IntegerValue();
            objA.Value = minValue;
            await SimpleValueValidTest(objA, minValue, minValue.ToString());

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new IntegerValue();
            objB.InnerText = minValue.ToString();
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleValueValidTest(objB, minValue, minValue.ToString());

            foreach (var testValue in testValues)
            {
                Console.WriteLine("Explicit IntegerValue conversion with value {0} and testing", testValue);
                objB = IntegerValue.FromInt64(testValue);
                await Assert.That(IntegerValue.ToInt64(objB)).IsEqualTo(testValue);

                Console.WriteLine("Constructing with another instance with valid value...");
                objA = new IntegerValue(testValue);
                await SimpleValueValidTest(new IntegerValue(objA), testValue, testValue.ToString());

                Console.WriteLine("Verifying equality...");
                objA = new IntegerValue(testValue);
                objB = new IntegerValue(testValue);
                await Assert.That(objA.Equals(objB)).IsTrue();

                objA = new IntegerValue(testValue);
                objB = objA;
                await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
                await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");
            }

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new IntegerValue(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            var val = default(long);
            await InvalidOperation(objA, val, (a, b) => { b = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value...");
            objA = new IntegerValue();
            objA.InnerText = invalidValue;
            await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare(a, b));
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

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString(CultureInfo.InvariantCulture);
            var defaultObj = default(DecimalValue);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleValueValidTest(new DecimalValue(maxValue), maxValue, maxValue.ToString(CultureInfo.InvariantCulture));

            Console.WriteLine("Constructing with Max value and testing with Clone()...");
            await SimpleValueValidTest(new DecimalValue(maxValue).Clone() as DecimalValue, maxValue, maxValue.ToString(CultureInfo.InvariantCulture));

            Console.WriteLine("Set Value with Min value and testing...");
            var objA = new DecimalValue();
            objA.Value = minValue;
            await SimpleValueValidTest(objA, minValue, minValue.ToString(CultureInfo.InvariantCulture));

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new DecimalValue();
            objB.InnerText = minValue.ToString();
            await SimpleValueValidTest(objB, minValue, minValue.ToString(CultureInfo.InvariantCulture));

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleValueValidTest(objB, minValue, minValue.ToString(CultureInfo.InvariantCulture));

            Console.WriteLine("Explicit decimal conversion with value {0} and testing", validValue);
            objB = DecimalValue.FromDecimal(validValue);
            await Assert.That(DecimalValue.ToDecimal(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value...");
            objA = new DecimalValue(validValue);
            await SimpleValueValidTest(new DecimalValue(objA), validValue, validValue.ToString(CultureInfo.InvariantCulture));

            Console.WriteLine("Constructing with special value {0} and testing...", specialValue1);
            await SimpleValueValidTest(new DecimalValue(specialValue1), specialValue1, specialValue1.ToString(CultureInfo.InvariantCulture));

            Console.WriteLine("Constructing with special value {0} and testing...", specialValue2);
            await SimpleValueValidTest(new DecimalValue(specialValue2), specialValue2, specialValue2.ToString(CultureInfo.InvariantCulture));

            Console.WriteLine("Constructing with special value {0} and testing...", specialValue3);
            await SimpleValueValidTest(new DecimalValue(specialValue3), specialValue3, specialValue3.ToString(CultureInfo.InvariantCulture));

            Console.WriteLine("Verifying equality...");
            objA = new DecimalValue(validValue);
            objB = new DecimalValue(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new DecimalValue(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new DecimalValue(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            var val = default(decimal);
            await InvalidOperation(objA, val, (a, b) => { b = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value...");
            objA = new DecimalValue();
            objA.InnerText = invalidValue;
            await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare(a, b));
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
            var invalidStringInfinity = "infinity";
            var invalidStringNInfinity = "-infinity";
            var invalidStringINF = "Inf";
            var invalidStringNINF = "-Inf";
            var invalidStringValue = "Invalid String!";

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString();
            var defaultObj = default(SingleValue);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleValueValidTest(new SingleValue(maxValue), maxValue, maxValue.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Constructing with Max value and testing with Clone()...");
            await SimpleValueValidTest(new SingleValue(maxValue).Clone() as SingleValue, maxValue, maxValue.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Set Value with Min value and testing...");
            var objA = new SingleValue();
            objA.Value = minValue;
            await SimpleValueValidTest(objA, minValue, minValue.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new SingleValue();
            objB.InnerText = minValue.ToString("R", CultureInfo.InvariantCulture);
            await SimpleValueValidTest(objB, minValue, minValue.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleValueValidTest(objB, minValue, minValue.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Explicit SingleValue conversion with value {0} and testing", validValue);
            objB = SingleValue.FromSingle(validValue);
            await Assert.That(SingleValue.ToSingle(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value...");
            objA = new SingleValue(validValue);
            await SimpleValueValidTest(new SingleValue(objA), validValue, validValue.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Constructing with special value {0} and testing...", specialEpsilon);
            await SimpleValueValidTest(new SingleValue(specialEpsilon), specialEpsilon, specialEpsilon.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Constructing with special value {0} and testing...", specialPositiveInfinity);
            await SimpleValueValidTest(new SingleValue(specialPositiveInfinity), specialPositiveInfinity, PositiveInfinity);

            Console.WriteLine("Constructing with special value {0} and testing...", specialNegativeInfinity);
            await SimpleValueValidTest(new SingleValue(specialNegativeInfinity), specialNegativeInfinity, NegativeInfinity);

            Console.WriteLine("Constructing with special value {0} and testing...", specialNaN);
            await SimpleValueValidTest(new SingleValue(specialNaN), specialNaN, specialNaN.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Set InnerText with special value {0} and testing...", specialStringINF);
            objA = new SingleValue();
            objA.InnerText = specialStringINF;
            await SimpleValueValidTest(objA, float.PositiveInfinity, specialStringINF);

            Console.WriteLine("Set InnerText with special value {0} and testing...", specialStringNINF);
            objA = new SingleValue();
            objA.InnerText = specialStringNINF;
            await SimpleValueValidTest(objA, float.NegativeInfinity, specialStringNINF);

            Console.WriteLine("Set InnerText with special value {0} and testing...", specialStringInfinity);
            objA = new SingleValue();
            objA.InnerText = specialStringInfinity;
            await SimpleValueValidTest(objA, float.PositiveInfinity, specialStringInfinity);

            Console.WriteLine("Set InnerText with special value {0} and testing...", specialStringNInfinity);
            objA = new SingleValue();
            objA.InnerText = specialStringNInfinity;
            await SimpleValueValidTest(objA, float.NegativeInfinity, specialStringNInfinity);

            Console.WriteLine("Verifying equality...");
            objA = new SingleValue(validValue);
            objB = new SingleValue(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new SingleValue(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new SingleValue(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            var val = default(float);
            await InvalidOperation(objA, val, (a, b) => { b = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidStringValue);
            objA = new SingleValue();
            objA.InnerText = invalidStringValue;
            await InvalidOperation(objA, invalidStringValue, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidStringINF);
            objA = new SingleValue();
            objA.InnerText = invalidStringINF;
            await InvalidOperation(objA, invalidStringINF, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidStringNINF);
            objA = new SingleValue();
            objA.InnerText = invalidStringNINF;
            await InvalidOperation(objA, invalidStringNINF, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidStringInfinity);
            objA = new SingleValue();
            objA.InnerText = invalidStringInfinity;
            await InvalidOperation(objA, invalidStringInfinity, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidStringNInfinity);
            objA = new SingleValue();
            objA.InnerText = invalidStringNInfinity;
            await InvalidOperation(objA, invalidStringNInfinity, (a, b) => ActionOfCompare(a, b));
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
            var invalidStringInfinity = "infinity";
            var invalidStringNInfinity = "-infinity";
            var invalidStringINF = "Inf";
            var invalidStringNINF = "-Inf";
            var invalidStringValue = "Invalid String!";

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString(CultureInfo.InvariantCulture);
            var defaultObj = default(DoubleValue);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleValueValidTest(new DoubleValue(maxValue), maxValue, maxValue.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Constructing with Max value and testing with Clone()...");
            await SimpleValueValidTest(new DoubleValue(maxValue).Clone() as DoubleValue, maxValue, maxValue.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Set Value with Min value and testing...");
            var objA = new DoubleValue();
            objA.Value = minValue;
            await SimpleValueValidTest(objA, minValue, minValue.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new DoubleValue();
            objB.InnerText = minValue.ToString("R", CultureInfo.InvariantCulture);
            await SimpleValueValidTest(objB, minValue, minValue.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleValueValidTest(objB, minValue, minValue.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Explicit Double conversion with value {0} and testing", validValue);
            objB = DoubleValue.FromDouble(validValue);
            await Assert.That(DoubleValue.ToDouble(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value...");
            objA = new DoubleValue(validValue);
            await SimpleValueValidTest(new DoubleValue(objA), validValue, validValue.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Constructing with special value {0} and testing...", specialEpsilon);
            await SimpleValueValidTest(new DoubleValue(specialEpsilon), specialEpsilon, specialEpsilon.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Constructing with special value {0} and testing...", specialPositiveInfinity);
            await SimpleValueValidTest(new DoubleValue(specialPositiveInfinity), specialPositiveInfinity, positiveInfinity);

            Console.WriteLine("Constructing with special value {0} and testing...", specialNegativeInfinity);
            await SimpleValueValidTest(new DoubleValue(specialNegativeInfinity), specialNegativeInfinity, negativeInfinity);

            Console.WriteLine("Constructing with special value {0} and testing...", specialNaN);
            await SimpleValueValidTest(new DoubleValue(specialNaN), specialNaN, specialNaN.ToString("R", CultureInfo.InvariantCulture));

            Console.WriteLine("Set InnerText with special value {0} and testing...", specialStringINF);
            objA = new DoubleValue();
            objA.InnerText = specialStringINF;
            await SimpleValueValidTest(objA, double.PositiveInfinity, specialStringINF);

            Console.WriteLine("Set InnerText with special value {0} and testing...", specialStringNINF);
            objA = new DoubleValue();
            objA.InnerText = specialStringNINF;
            await SimpleValueValidTest(objA, double.NegativeInfinity, specialStringNINF);

            Console.WriteLine("Set InnerText with special value {0} and testing...", specialStringInfinity);
            objA = new DoubleValue();
            objA.InnerText = specialStringInfinity;
            await SimpleValueValidTest(objA, double.PositiveInfinity, specialStringInfinity);

            Console.WriteLine("Set InnerText with special value {0} and testing...", specialStringNInfinity);
            objA = new DoubleValue();
            objA.InnerText = specialStringNInfinity;
            await SimpleValueValidTest(objA, double.NegativeInfinity, specialStringNInfinity);

            Console.WriteLine("Verifying equality...");
            objA = new DoubleValue(validValue);
            objB = new DoubleValue(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new DoubleValue(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new DoubleValue(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            var val = default(double);
            await InvalidOperation(objA, val, (a, b) => { b = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidStringValue);
            objA = new DoubleValue();
            objA.InnerText = invalidStringValue;
            await InvalidOperation(objA, invalidStringValue, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidStringINF);
            objA = new DoubleValue();
            objA.InnerText = invalidStringINF;
            await InvalidOperation(objA, invalidStringINF, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidStringNINF);
            objA = new DoubleValue();
            objA.InnerText = invalidStringNINF;
            await InvalidOperation(objA, invalidStringNINF, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidStringInfinity);
            objA = new DoubleValue();
            objA.InnerText = invalidStringInfinity;
            await InvalidOperation(objA, invalidStringInfinity, (a, b) => ActionOfCompare(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidStringNInfinity);
            objA = new DoubleValue();
            objA.InnerText = invalidStringNInfinity;
            await InvalidOperation(objA, invalidStringNInfinity, (a, b) => ActionOfCompare(a, b));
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

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString();
            var defaultObj = default(DateTimeValue);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleValueValidTest(new DateTimeValue(maxValue), maxValue, maxValue.ToString(datatimePattern));

            Console.WriteLine("Constructing with Max value and testing with Clone()...");
            await SimpleValueValidTest(new DateTimeValue(maxValue).Clone() as DateTimeValue, maxValue, maxValue.ToString(datatimePattern));

            Console.WriteLine("Set Value with Min value and testing...");
            var objA = new DateTimeValue();
            objA.Value = minValue;
            await SimpleValueValidTest(objA, minValue, minValue.ToString(datatimePattern));

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new DateTimeValue();
            objB.InnerText = minValue.ToString(datatimePattern);
            await SimpleValueValidTest(objB, minValue, minValue.ToString(datatimePattern));

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleValueValidTest(objB, minValue, minValue.ToString(datatimePattern));

            Console.WriteLine("Explicit conversion with value {0} and testing", validValue);
            objB = DateTimeValue.FromDateTime(validValue);
            await Assert.That(DateTimeValue.ToDateTime(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value...");
            objA = new DateTimeValue(validValue);
            await SimpleValueValidTest(new DateTimeValue(objA), validValue, validValue.ToString(datatimePattern));

            Console.WriteLine("Verifying equality...");
            objA = new DateTimeValue(validValue);
            objB = new DateTimeValue(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new DateTimeValue(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new DateTimeValue(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            var val = default(DateTime);
            await InvalidOperation(objA, val, (a, b) => { b = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value...");
            objA = new DateTimeValue();
            objA.InnerText = invalidValue;
            await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare(a, b));
        }

        #region Common Functions

        private async Task InvalidOperation<T>(OpenXmlSimpleValue<T> a, OpenXmlSimpleValue<T> b,
            Func<OpenXmlSimpleValue<T>, OpenXmlSimpleValue<T>, Task> action)
            where T : struct
        {
            try
            {
                await action(a, b);
                Assert.Fail("Action executed without any exception.");
            }
            catch (Exception e)
            {
                Console.WriteLine($"Warning: {e}");
                Console.WriteLine("Expected {0} Caught!", e.GetType().Name);
            }
        }

        private async Task InvalidOperation<T1, T2>(
            OpenXmlSimpleValue<T1> a, T2 b,
            Func<OpenXmlSimpleValue<T1>, T2, Task> action)
            where T1 : struct
        {
            try
            {
                await action(a, b);
                Assert.Fail("Action executed without any exception.");
            }
            catch (Exception e)
            {
                Console.WriteLine($"Warning: {e}");
                Console.WriteLine("Expected {0} Caught!", e.GetType().Name);
            }
        }

        private async Task ActionOfCompare<T>(OpenXmlSimpleValue<T> a, OpenXmlSimpleValue<T> b)
            where T : struct
        {
            Console.WriteLine(string.Format("ObjectA {0} value.", a.HasValue ? "HAS" : "has NO"));
            Console.WriteLine(string.Format("ObjectB {0} value.", b.HasValue ? "HAS" : "has NO"));
            await Assert.That(b.Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
            await Assert.That(b.Equals(a.Value)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
        }

        private async Task ActionOfCompare<T1, T2>(OpenXmlSimpleValue<T1> a, T2 b)
            where T1 : struct
        {
            Console.WriteLine(string.Format("ObjectA {0} value.", a.HasValue ? "HAS" : "has NO"));
            await Assert.That(b.Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
            await Assert.That(b.Equals(a.Value)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
        }

        private async Task SimpleValueValidTest<T>(OpenXmlSimpleValue<T> oxObj, T expectedValue, string expectedText)
            where T : struct
        {
            Console.WriteLine("Entering Generic Test Method...");

            var stringValue = oxObj.InnerText;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj.ToString();
            await Assert.That(stringValue).IsEqualTo(expectedText);

            await Assert.That(oxObj.HasValue).IsTrue().Because(string.Format("{0} with valid value has NO value.", oxObj.GetType().Name));
            await Assert.That(oxObj.Value.Equals(expectedValue)).IsTrue().Because(string.Format("Property Value {0} does NOT equal to expected {1}.", oxObj.Value, expectedValue));

            T val = oxObj;
            await Assert.That(val.Equals(expectedValue)).IsTrue().Because(string.Format("{0} operator result {1} does NOT equal to expected {2}.", typeof(T).Name, val, expectedValue));

            val = oxObj;
            await Assert.That(val.Equals(expectedValue)).IsTrue().Because(string.Format("{0} operator result {1} does NOT equal to expected {2}.", typeof(OpenXmlSimpleValue<T>).Name, val, expectedValue));

            Console.WriteLine("Leaving Generic Test Method...");
        }

        private async Task SimpleValueValidTestNonGeneric(Int32Value oxObj, int expectedValue, string expectedText)
        {
            Console.WriteLine("Entering Non-Generic Test Method...");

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

            Console.WriteLine("Leaving Non-Generic Test Method...");
        }
        #endregion Common Functions
    }
}
