// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests
{
    // OpenXmlSimpleType
    //   DocumentFormat.OpenXml.EnumValue<T>
    //   DocumentFormat.OpenXml.ListValue<T>
    //   DocumentFormat.OpenXml.StringValue
    //   DocumentFormat.OpenXml.Base64BinaryValue
    //   DocumentFormat.OpenXml.HexBinaryValue
    //   DocumentFormat.OpenXml.OpenXmlSimpleValue<T>
    public class OpenXmlSimpleTypeTest : OpenXmlDomTestBase
    {
        #region EnumValue

        [Test]
        public async Task EnumValueTest()
        {
            var tablecellmar = new DocumentFormat.OpenXml.Wordprocessing.TableCellMarginDefault();
            tablecellmar.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.LeftMargin());
            var leftmar = tablecellmar.TableCellLeftMargin;

            var defaultValue = default(HeaderFooterValues);
            var validValue = HeaderFooterValues.Even;
            var validValue1 = HeaderFooterValues.Default;
            var validValue2 = HeaderFooterValues.First;
            HeaderFooterValues validValue0i = default;

            var validString0 = "even";
            var validString1 = "default";
            var validString2 = "first";

            var invalidNum0 = "0";
            var invalidNum1 = "1";
            var invalidNum2 = "2";
            var invalidNum3 = "3";
            var invalidNum10 = "10";
            var invalidString0 = validString0.ToUpper();
            var invalidString1 = validString1 + "," + validString0;
            var invalidString2 = "undefined";
            var invalidValue3i = new HeaderFooterValues("invalid");

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue.ToString();
            var defaultObj = default(EnumValue<HeaderFooterValues>);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with value {0} and testing...", validValue);
            await SimpleValueValidTest(new EnumValue<HeaderFooterValues>(validValue), validValue, validString0);

            Console.WriteLine("Constructing with value {0} and testing...", validValue0i);
            await SimpleValueValidTest(new EnumValue<HeaderFooterValues>(validValue0i), validValue0i, validString0);

            Console.WriteLine("Constructing with value {0} and testing with Clone()...", validValue1);
            var clone = new EnumValue<HeaderFooterValues>(validValue1).Clone();
            await SimpleValueValidTest(clone as EnumValue<HeaderFooterValues>, validValue1, validString1);  // O14: 253869

            Console.WriteLine("Set Value with value {0} and testing...", validValue2);
            var objA = new EnumValue<HeaderFooterValues>();
            objA.Value = validValue2;
            await SimpleValueValidTest(objA, validValue2, validString2);

            Console.WriteLine("Set InnerText with value {0} and testing...", validString0);
            var objB = new EnumValue<HeaderFooterValues>();
            objB.InnerText = validString0;
            await SimpleValueValidTest(objB, validValue, validString0);

            Console.WriteLine("Set InnerText with value {0} and testing...", validString1);
            objB = new EnumValue<HeaderFooterValues>();
            objB.InnerText = validString1;
            await SimpleValueValidTest(objB, validValue1, validString1);

            Console.WriteLine("Set InnerText with value {0} and testing...", validString2);
            objB = new EnumValue<HeaderFooterValues>();
            objB.InnerText = validString2.ToString();
            await SimpleValueValidTest(objB, validValue2, validString2.ToString());

            Console.WriteLine("Implicit T Operator with value {0} and testing...", validValue);
            objB = validValue;
            await SimpleValueValidTest(objB, validValue, validString0);

            Console.WriteLine("Constructing with another instance with valid value {0}...", validValue);
            objA = new EnumValue<HeaderFooterValues>(validValue);
            await SimpleValueValidTest(new EnumValue<HeaderFooterValues>(objA), validValue, validString0); // O14: 253871

            Console.WriteLine("Verifying equality...");
            objA = new EnumValue<HeaderFooterValues>(validValue);
            objB = new EnumValue<HeaderFooterValues>(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new EnumValue<HeaderFooterValues>(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with invalid value {0} and testing...", invalidValue3i);
            try
            {
                objA = new EnumValue<HeaderFooterValues>(invalidValue3i);
                await InvalidOperation(objA, invalidValue3i, (a, expectedValue) => ActionOfCompare(a, expectedValue));  // O14: 253876
            }
            catch (System.ArgumentOutOfRangeException)
            {
                Console.WriteLine("Expected exception caught when constructing an EunumValue with invalid value.");
            }

            Console.WriteLine("ErrorHandling: Assigning Value with invalid value {0} and testing...", invalidValue3i);
            try
            {
                objA = new EnumValue<HeaderFooterValues>();
                objA.Value = invalidValue3i;
                await InvalidOperation(objA, invalidValue3i, (a, expectedValue) => ActionOfCompare(a, expectedValue));  // O14: 253876
            }
            catch (System.ArgumentOutOfRangeException)
            {
                Console.WriteLine("Expected exception caught when assigning Value with invalid value.");
            }

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, expectedValue) => { expectedValue = new EnumValue<HeaderFooterValues>(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit string operator on null reference...");
            objA = null;
            var val = default(HeaderFooterValues);
            await InvalidOperation(objA, val, (a, expectedValue) => { expectedValue = a; return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidNum0);
            objA = new EnumValue<HeaderFooterValues>();
            objA.InnerText = invalidNum0;
            await InvalidOperation(objA, invalidNum0, (a, expectedValue) => ActionOfCompare(a, expectedValue));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidNum1);
            objA = new EnumValue<HeaderFooterValues>();
            objA.InnerText = invalidNum1;
            await InvalidOperation(objA, invalidNum1, (a, expectedValue) => ActionOfCompare(a, expectedValue));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidNum2);
            objA = new EnumValue<HeaderFooterValues>();
            objA.InnerText = invalidNum2;
            await InvalidOperation(objA, invalidNum2, (a, expectedValue) => ActionOfCompare(a, expectedValue));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidNum3);
            objA = new EnumValue<HeaderFooterValues>();
            objA.InnerText = invalidNum3;
            await InvalidOperation(objA, invalidNum3, (a, expectedValue) => ActionOfCompare(a, expectedValue));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidNum10);
            objA = new EnumValue<HeaderFooterValues>();
            objA.InnerText = invalidNum10;
            await InvalidOperation(objA, invalidNum10, (a, expectedValue) => ActionOfCompare(a, expectedValue));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidString0);
            objA = new EnumValue<HeaderFooterValues>();
            objA.InnerText = invalidString0;
            await InvalidOperation(objA, invalidString0, (a, expectedValue) => ActionOfCompare(a, expectedValue));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidString1);
            objA = new EnumValue<HeaderFooterValues>();
            objA.InnerText = invalidString1;
            await InvalidOperation(objA, invalidString1, (a, expectedValue) => ActionOfCompare(a, expectedValue));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidString2);
            objA = new EnumValue<HeaderFooterValues>();
            objA.InnerText = invalidString2;
            await InvalidOperation(objA, invalidString2, (a, expectedValue) => ActionOfCompare(a, expectedValue));
        }

        private async Task InvalidOperation<T1, T2>(EnumValue<T1> a, T2 expectedValue, Func<EnumValue<T1>, T2, Task> action)
            where T1 : struct, IEnumValue, IEnumValueFactory<T1>
        {
            try
            {
                await action(a, expectedValue);
                Assert.Fail("Action executed without any exception.");
            }
            catch (Exception e)
            {
                Console.WriteLine($"Warning: {e.ToString()}");
                Console.WriteLine("Expected {0} Caught!", e.GetType().Name);
            }
        }

        private async Task ActionOfCompare<T1, T2>(EnumValue<T1> a, T2 expectedValue)
            where T1 : struct, IEnumValue, IEnumValueFactory<T1>
        {
            Console.WriteLine(string.Format("ObjectA {0} value.", a.HasValue ? "HAS" : "has NO"));
            await Assert.That(expectedValue.Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
            await Assert.That(expectedValue.Equals(a.Value)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
        }

        private async Task SimpleValueValidTest<T>(EnumValue<T> oxObj, T expectedValue, string expectedText)
            where T : struct, IEnumValue, IEnumValueFactory<T>
        {
            Console.WriteLine("Entering Non-Generic Test Method...");

            var stringValue = oxObj.InnerText;
            await Assert.That(stringValue).IsNotNull();
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj.ToString();
            await Assert.That(stringValue).IsEqualTo(expectedText);

            await Assert.That(oxObj.HasValue).IsTrue().Because(string.Format("{0} with valid value has NO value.", oxObj.GetType().Name));
            await Assert.That(oxObj.Value.Equals(expectedValue)).IsTrue().Because(string.Format("Property Value {0} does NOT equal to expected {1}.", oxObj.Value, expectedValue));

            T val = oxObj;
            await Assert.That(val.Equals(expectedValue)).IsTrue().Because(string.Format("{0} operator result {1} does NOT equal to expected {2}.", typeof(T).Name, val, expectedValue));

            Console.WriteLine("Leaving Non-Generic Test Method...");
        }

        #endregion EnumValue

        #region ListValue
        [Test]
        public async Task ListValueTest()
        {
            // String, Int32, UInt32, Boolean used as T in OpenXml SDK
            var defaultValue = default(string);
            var validString = "Normal String Content";
            var validValue = validString.Split().Select(s => new StringValue(s));
            var specialString = validString + " " + string.Empty + " " + validString;
            var specialValue = new List<StringValue>((validValue.Count() * 2) + 1);
            specialValue.AddRange(validValue);
            specialValue.Add(new StringValue(string.Empty));
            specialValue.AddRange(validValue);

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue;
            var defaultObj = default(ListValue<StringValue>);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with value {0} and testing...", validString);
            await SimpleValueValidTest1(new ListValue<StringValue>(validValue), validValue, validString);

            Console.WriteLine("Constructing with value {0} and testing with Clone()...", validString);
            await SimpleValueValidTest1(new ListValue<StringValue>(validValue).Clone() as ListValue<StringValue>, validValue, validString);

            Console.WriteLine("Since property Items is read only, no need to set Items.");

            Console.WriteLine("Set InnerText with value {0} and testing...", validValue);
            var objB = new ListValue<StringValue>();
            objB.InnerText = validString;
            await SimpleValueValidTest1(objB, validValue, validString);

            Console.WriteLine("Constructing with another instance with valid value {0}...", validString);
            var objA = new ListValue<StringValue>(validValue);
            await SimpleValueValidTest1(new ListValue<StringValue>(objA), validValue, validString);

            Console.WriteLine("Constructing with special value {0} and testing...", specialString);
            await SimpleValueValidTest1(new ListValue<StringValue>(specialValue), specialValue, specialString);

            Console.WriteLine("Verifying reference type behavior...");
            objA = new ListValue<StringValue>(validValue);
            objB = new ListValue<StringValue>(validValue);
            await Assert.That(object.Equals(objA, objB)).IsFalse().Because("Two instances with same value but constructed separated are Equal.");
            objA = new ListValue<StringValue>(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new ListValue<StringValue>(a); return Task.CompletedTask; });
        }

        private async Task InvalidOperation<T1, T2>(ListValue<T1> a, T2 b, Func<ListValue<T1>, T2, Task> action)
            where T1 : OpenXmlSimpleType, new()
        {
            try
            {
                await action(a, b);
                Assert.Fail("Action executed without any exception.");
            }
            catch (Exception e)
            {
                Console.WriteLine($"Warning: {e.ToString()}");
                Console.WriteLine("Expected {0} Caught!", e.GetType().Name);
            }
        }

        private async Task InvalidOperation<T1, T2, T3>(ListValue<T1> a, T2 b, T3 c, Func<ListValue<T1>, T2, T3, Task> action)
            where T1 : OpenXmlSimpleType, new()
        {
            try
            {
                await action(a, b, c);
                Assert.Fail("Action executed without any exception.");
            }
            catch (Exception e)
            {
                Console.WriteLine($"Warning: {e.ToString()}");
                Console.WriteLine("Expected {0} Caught!", e.GetType().Name);
            }
        }

        private async Task ActionOfCompare1<T1>(ListValue<T1> a, IEnumerable<T1> expectedValue, string expectedText)
            where T1 : OpenXmlSimpleType, new()
        {
            Console.WriteLine(string.Format("ObjectA {0} value.", a.HasValue ? "HAS" : "has NO"));
            await Assert.That(expectedText.Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
            await Assert.That(IsSequenceEqual(a.Items, expectedValue)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
        }

        private async Task SimpleValueValidTest1<T>(ListValue<T> oxObj, IEnumerable<T> expectedValue, string expectedText)
            where T : OpenXmlSimpleType, new()
        {
            Console.WriteLine("Entering Non-Generic Test Method...");

            var stringValue = oxObj.InnerText;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj.ToString();
            await Assert.That(stringValue).IsEqualTo(expectedText);

            await Assert.That(oxObj.HasValue).IsTrue().Because(string.Format("{0} with valid value has NO value.", oxObj.GetType().Name));
            await Assert.That(IsSequenceEqual(oxObj.Items, expectedValue)).IsTrue().Because(string.Format("Property Items {0} does NOT equal to expected {1}.", oxObj.Items, expectedValue));

            Console.WriteLine("Leaving Non-Generic Test Method...");
        }

        private bool IsSequenceEqual<T1>(ICollection<T1> items, IEnumerable<T1> listB)
            where T1 : OpenXmlSimpleType, new()
        {
            if (items is null)
            {
                throw new ArgumentNullException(nameof(items));
            }

            if (listB is null)
            {
                throw new ArgumentNullException(nameof(listB));
            }

            return items.Select(i => i.ToString()).SequenceEqual(listB.Select(t => t.ToString()));
        }

        #endregion ListValue

        #region StringValue
        [Test]
        public async Task StringValueTest()
        {
            var defaultValue = default(string);
            var validValue = "Normal String Content";
            var specialString = @"</pPr>";
            var specialString2 = @"</w:pPr>";
            var specialString3 = string.Empty;

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue;
            var defaultObj = default(StringValue);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with value {0} and testing...", validValue);
            await SimpleValueValidTest1(new StringValue(validValue), validValue, validValue.ToString());

            Console.WriteLine("Constructing with value {0} and testing with Clone()...", validValue);
            await SimpleValueValidTest1(new StringValue(validValue).Clone() as StringValue, validValue, validValue.ToString());

            Console.WriteLine("Set Value with value {0} and testing...", validValue);
            var objA = new StringValue();
            objA.Value = validValue;
            await SimpleValueValidTest1(objA, validValue, validValue.ToString());

            Console.WriteLine("Set InnerText with value {0} and testing...", validValue);
            var objB = new StringValue();
            objB.InnerText = validValue.ToString();
            await SimpleValueValidTest1(objB, validValue, validValue.ToString());

            Console.WriteLine("Constructing with value {0} and testing...", specialString2);
            await SimpleValueValidTest1(new StringValue(specialString2), specialString2, specialString2.ToString());

            Console.WriteLine("Set InnerText with value {0} and testing...", specialString);
            objB = new StringValue();
            objB.InnerText = specialString.ToString();
            await SimpleValueValidTest1(objB, specialString, specialString.ToString());

            Console.WriteLine("Set InnerText with value {0} and testing...", specialString3);
            objB = new StringValue();
            objB.InnerText = specialString3.ToString();
            await SimpleValueValidTest1(objB, specialString3, specialString3.ToString());

            Console.WriteLine("Implicit String Operator with value {0} and testing...", validValue);
            objB = validValue;
            await SimpleValueValidTest1(objB, validValue, validValue.ToString());

            Console.WriteLine("Constructing with another instance with valid value {0}...", validValue);
            objA = new StringValue(validValue);
            await SimpleValueValidTest1(new StringValue(objA), validValue, validValue.ToString());

            Console.WriteLine("Verifying equality...");
            objA = new StringValue(validValue);
            objB = new StringValue(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new StringValue(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Implicit string operator on null reference...");
            objA = null;
            var val = string.Empty;
            val = objA;
            if (val is null)
            {
                Console.WriteLine("implicit string operator on null reference returned null, as expected.");
            }
            else
            {
                Assert.Fail("Implicit string operator on null reference return NON-null.");
            }
        }

        private async Task InvalidOperation<T>(
            StringValue a, T expectedValue,
            Func<StringValue, T, Task> action)
        {
            try
            {
                await action(a, expectedValue);
                Assert.Fail("Action executed without any exception.");
            }
            catch (Exception e)
            {
                Console.WriteLine($"Warning: {e.ToString()}");
                Console.WriteLine("Expected {0} Caught!", e.GetType().Name);
            }
        }

        private async Task ActionOfCompare1<T>(StringValue a, T expectedValue)
        {
            Console.WriteLine(string.Format("ObjectA {0} value.", a.HasValue ? "HAS" : "has NO"));
            await Assert.That(expectedValue.Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
            await Assert.That(expectedValue.Equals(a.Value)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
        }

        private async Task SimpleValueValidTest1(StringValue oxObj, string expectedValue, string expectedText)
        {
            Console.WriteLine("Entering Non-Generic Test Method...");

            var stringValue = oxObj.InnerText;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj.ToString();
            await Assert.That(stringValue).IsEqualTo(expectedText);

            await Assert.That(oxObj.HasValue).IsTrue().Because(string.Format("{0} with valid value has NO value.", oxObj.GetType().Name));
            await Assert.That(oxObj.Value.Equals(expectedValue)).IsTrue().Because(string.Format("Property Value {0} does NOT equal to expected {1}.", oxObj.Value, expectedValue));

            string val = oxObj as OpenXmlSimpleType;
            await Assert.That(val.Equals(expectedValue)).IsTrue().Because(string.Format("{0} operator result {1} does NOT equal to expected {2}.", typeof(OpenXmlSimpleType).Name, val, expectedValue));

            Console.WriteLine("Leaving Non-Generic Test Method...");
        }
        #endregion StringValue

        #region Base64BinaryValue
        [Test]
        public async Task Base64BinaryValueTest()
        {
            var defaultValue = default(string);
            var validValue = "Normal String Content";
            var specialString = @"</pPr>";
            var specialString2 = @"</w:pPr>";
            var specialString3 = string.Empty;

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue;
            var defaultObj = default(Base64BinaryValue);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with value {0} and testing...", validValue);
            await SimpleValueValidTest1(new Base64BinaryValue(validValue), validValue, validValue.ToString());

            Console.WriteLine("Constructing with value {0} and testing with Clone()...", validValue);
            await SimpleValueValidTest1(new Base64BinaryValue(validValue).Clone() as Base64BinaryValue, validValue, validValue.ToString());

            Console.WriteLine("Set Value with value {0} and testing...", validValue);
            var objA = new Base64BinaryValue();
            objA.Value = validValue;
            await SimpleValueValidTest1(objA, validValue, validValue.ToString());

            Console.WriteLine("Set InnerText with value {0} and testing...", validValue);
            var objB = new Base64BinaryValue();
            objB.InnerText = validValue.ToString();
            await SimpleValueValidTest1(objB, validValue, validValue.ToString());

            Console.WriteLine("Constructing with value {0} and testing...", specialString2);
            await SimpleValueValidTest1(new Base64BinaryValue(specialString2), specialString2, specialString2.ToString());

            Console.WriteLine("Set InnerText with value {0} and testing...", specialString);
            objB = new Base64BinaryValue();
            objB.InnerText = specialString.ToString();
            await SimpleValueValidTest1(objB, specialString, specialString.ToString());

            Console.WriteLine("Set InnerText with value {0} and testing...", specialString3);
            objB = new Base64BinaryValue();
            objB.InnerText = specialString3.ToString();
            await SimpleValueValidTest1(objB, specialString3, specialString3.ToString());

            Console.WriteLine("Implicit String Operator with value {0} and testing...", validValue);
            objB = validValue;
            await SimpleValueValidTest1(objB, validValue, validValue.ToString());

            Console.WriteLine("Explicit string conversion with value {0} and testing", validValue);
            objB = Base64BinaryValue.FromString(validValue);
            await Assert.That(Base64BinaryValue.ToString(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value {0}...", validValue);
            objA = new Base64BinaryValue(validValue);
            await SimpleValueValidTest1(new Base64BinaryValue(objA), validValue, validValue.ToString());

            Console.WriteLine("Verifying equality...");
            objA = new Base64BinaryValue(validValue);
            objB = new Base64BinaryValue(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new Base64BinaryValue(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, expectedValue) => { expectedValue = new Base64BinaryValue(a); return Task.CompletedTask; });
        }

        private async Task InvalidOperation<T>(
            Base64BinaryValue a, T expectedValue,
            Func<Base64BinaryValue, T, Task> action)
        {
            try
            {
                await action(a, expectedValue);
                Assert.Fail("Action executed without any exception.");
            }
            catch (Exception e)
            {
                Console.WriteLine($"Warning: {e.ToString()}");
                Console.WriteLine("Expected {0} Caught!", e.GetType().Name);
            }
        }

        private async Task ActionOfCompare1<T>(Base64BinaryValue a, T expectedValue)
        {
            Console.WriteLine(string.Format("ObjectA {0} value.", a.HasValue ? "HAS" : "has NO"));
            await Assert.That(expectedValue.Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
            await Assert.That(expectedValue.Equals(a.Value)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
        }

        private async Task SimpleValueValidTest1(Base64BinaryValue oxObj, string expectedValue, string expectedText)
        {
            Console.WriteLine("Entering Non-Generic Test Method...");

            var stringValue = oxObj.InnerText;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj.ToString();
            await Assert.That(stringValue).IsEqualTo(expectedText);

            await Assert.That(oxObj.HasValue).IsTrue().Because(string.Format("{0} with valid value has NO value.", oxObj.GetType().Name));
            await Assert.That(oxObj.Value.Equals(expectedValue)).IsTrue().Because(string.Format("Property Value {0} does NOT equal to expected {1}.", oxObj.Value, expectedValue));

            string val = oxObj as OpenXmlSimpleType;
            await Assert.That(val.Equals(expectedValue)).IsTrue().Because(string.Format("{0} operator result {1} does NOT equal to expected {2}.", typeof(OpenXmlSimpleType).Name, val, expectedValue));

            Console.WriteLine("Leaving Non-Generic Test Method...");
        }
        #endregion Base64BinaryValue

        #region HexBinaryValue
        [Test]
        public async Task HexBinaryValueTest()
        {
            var defaultValue = default(string);
            var validValue = "Normal String Content";
            var specialString = @"</pPr>";
            var specialString2 = @"</w:pPr>";
            var specialString3 = string.Empty;

            Console.WriteLine("Testing default value...");
            var expectedText = defaultValue;
            var defaultObj = default(HexBinaryValue);
            await Assert.That(defaultObj).IsNull();

            Console.WriteLine("Constructing with value {0} and testing...", validValue);
            await SimpleValueValidTest(new HexBinaryValue(validValue), validValue, validValue.ToString());

            Console.WriteLine("Constructing with value {0} and testing with Clone()...", validValue);
            await SimpleValueValidTest(new HexBinaryValue(validValue).Clone() as HexBinaryValue, validValue, validValue.ToString());

            Console.WriteLine("Set Value with value {0} and testing...", validValue);
            var objA = new HexBinaryValue();
            objA.Value = validValue;
            await SimpleValueValidTest(objA, validValue, validValue.ToString());

            Console.WriteLine("Set InnerText with value {0} and testing...", validValue);
            var objB = new HexBinaryValue();
            objB.InnerText = validValue.ToString();
            await SimpleValueValidTest(objB, validValue, validValue.ToString());

            Console.WriteLine("Constructing with value {0} and testing...", specialString2);
            await SimpleValueValidTest(new HexBinaryValue(specialString2), specialString2, specialString2.ToString());

            Console.WriteLine("Set InnerText with value {0} and testing...", specialString);
            objB = new HexBinaryValue();
            objB.InnerText = specialString.ToString();
            await SimpleValueValidTest(objB, specialString, specialString.ToString());

            Console.WriteLine("Set InnerText with value {0} and testing...", specialString3);
            objB = new HexBinaryValue();
            objB.InnerText = specialString3.ToString();
            await SimpleValueValidTest(objB, specialString3, specialString3.ToString());

            Console.WriteLine("Implicit String Operator with value {0} and testing...", validValue);
            objB = validValue;
            await SimpleValueValidTest(objB, validValue, validValue.ToString());

            Console.WriteLine("Explicit string conversion with value {0} and testing", validValue);
            objB = HexBinaryValue.FromString(validValue);
            await Assert.That(HexBinaryValue.ToString(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value {0}...", validValue);
            objA = new HexBinaryValue(validValue);
            await SimpleValueValidTest(new HexBinaryValue(objA), validValue, validValue.ToString());

            Console.WriteLine("Verifying equality...");
            objA = new HexBinaryValue(validValue);
            objB = new HexBinaryValue(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new HexBinaryValue(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, expectedValue) => { expectedValue = new HexBinaryValue(a); return Task.CompletedTask; });
        }

        private async Task InvalidOperation<T>(
            HexBinaryValue a, T expectedValue,
            Func<HexBinaryValue, T, Task> action)
        {
            try
            {
                await action(a, expectedValue);
                Assert.Fail("Action executed without any exception.");
            }
            catch (Exception e)
            {
                Console.WriteLine($"Warning: {e.ToString()}");
                Console.WriteLine("Expected {0} Caught!", e.GetType().Name);
            }
        }

        private async Task SimpleValueValidTest(HexBinaryValue oxObj, string expectedValue, string expectedText)
        {
            Console.WriteLine("Entering Non-Generic Test Method...");

            var stringValue = oxObj.InnerText;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj.ToString();
            await Assert.That(stringValue).IsEqualTo(expectedText);

            await Assert.That(oxObj.HasValue).IsTrue().Because(string.Format("{0} with valid value has NO value.", oxObj.GetType().Name));
            await Assert.That(oxObj.Value.Equals(expectedValue)).IsTrue().Because(string.Format("Property Value {0} does NOT equal to expected {1}.", oxObj.Value, expectedValue));

            string val = oxObj as OpenXmlSimpleType;
            await Assert.That(val.Equals(expectedValue)).IsTrue().Because(string.Format("{0} operator result {1} does NOT equal to expected {2}.", typeof(OpenXmlSimpleType).Name, val, expectedValue));

            Console.WriteLine("Leaving Non-Generic Test Method...");
        }
        #endregion HexBinaryValue

        #region OnOffValue
        [Test]
        public async Task OnOffValueTest()
        {
            var maxValue = true;
            var minValue = false;
            var validValue = true;
            var validValueTrue = "true";
            var validValueFalse = "false";
            var validValueOn = "on";
            var validValueOff = "off";
            var validValue0 = "0";
            var validValue1 = "1";
            var invalidValueTrue = "True";
            var invalidValueFalse = "False";
            var invalidValue2 = "Invalid 0.1 String!";
            var invalidValue3 = "Invalid 1.0 String!";
            var invalidValue = "Invalid String!";

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleTypeValueValidTest(new OnOffValue(maxValue), maxValue, maxValue == true ? validValueTrue : validValueFalse);

            Console.WriteLine("Constructing with Max value and testing with Clone()....");
            await SimpleTypeValueValidTest(new OnOffValue(maxValue).Clone() as OnOffValue, maxValue, maxValue == true ? validValueTrue : validValueFalse);

            Console.WriteLine("Set Value with Min value and testing....");
            var objA = new OnOffValue();
            objA.Value = minValue;
            await SimpleTypeValueValidTest(objA, minValue, minValue == true ? validValueTrue : validValueFalse);

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new OnOffValue();
            objB.InnerText = minValue.ToString().ToLower(); // True -> true, False -> false
            await SimpleTypeValueValidTest(objB, minValue, minValue.ToString().ToLower());

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleTypeValueValidTest(objB, minValue, minValue == true ? validValueTrue : validValueFalse);

            Console.WriteLine("Explicit OnOffValue conversion with value {0} and testing", validValue);
            objB = OnOffValue.FromBoolean(validValue);
            await Assert.That(OnOffValue.ToBoolean(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value...");
            objA = new OnOffValue(validValue);
            await SimpleTypeValueValidTest(new OnOffValue(objA), validValue, validValue == true ? validValueTrue : validValueFalse);

            Console.WriteLine("Verifying equality...");
            objA = new OnOffValue(validValue);
            objB = new OnOffValue(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new OnOffValue(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("Setting InnerText as special value and testing...");
            objA = new OnOffValue();
            objA.InnerText = validValue0;
            await SimpleTypeValueValidTest(objA, false, validValue0);
            objA.InnerText = validValue1;
            await SimpleTypeValueValidTest(objA, true, validValue1);
            objA.InnerText = validValueFalse;
            await SimpleTypeValueValidTest(objA, false, validValueFalse);
            objA.InnerText = validValueTrue;
            await SimpleTypeValueValidTest(objA, true, validValueTrue);
            objA.InnerText = validValueOn;
            await SimpleTypeValueValidTest(objA, true, validValueOn);
            objA.InnerText = validValueOff;
            await SimpleTypeValueValidTest(objA, false, validValueOff);

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new OnOffValue(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            OnOffValue val = validValue;
            val = objA;
            if (val is null)
            {
                Console.WriteLine("implicit string operator on null reference returned null, as expected.");
            }
            else
            {
                Assert.Fail("Implicit string operator on null reference return NON-null.");
            }

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValueFalse);
            objA = new OnOffValue();
            objA.InnerText = invalidValueFalse;
            await InvalidOperation(objA, invalidValueFalse, (a, b) => ActionOfCompare1(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValueTrue);
            objA = new OnOffValue();
            objA.InnerText = invalidValueTrue;
            await InvalidOperation(objA, invalidValueTrue, (a, b) => ActionOfCompare1(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValue);
            objA = new OnOffValue();
            objA.InnerText = invalidValue;
            await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare1(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValue2);
            objA = new OnOffValue();
            objA.InnerText = invalidValue2;
            await InvalidOperation(objA, invalidValue2, (a, b) => ActionOfCompare1(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValue3);
            objA = new OnOffValue();
            objA.InnerText = invalidValue3;
            await InvalidOperation(objA, invalidValue3, (a, b) => ActionOfCompare1(a, b));
        }

        [Test]
        public async Task TrueFalseBlankValueTest()
        {
            var maxValue = true;
            var minValue = false;
            var validValue = true;
            var validValueTrue = "true";
            var validValueFalse = "false";
            var validValuet = "t";
            var validValuef = "f";
            var validValueBlank = string.Empty;
            var invalidValueTrue = "True";
            var invalidValueFalse = "False";
            var invalidValue2 = "Invalid 0.1 String!";
            var invalidValue3 = "Invalid 1.0 String!";
            var invalidValue = "Invalid String!";

            Console.WriteLine("Constructing with Max value and testing...");
            await SimpleTypeValueValidTest(new TrueFalseBlankValue(maxValue), maxValue, maxValue == true ? validValueTrue : validValueFalse);

            Console.WriteLine("Constructing with Max value and testing with Clone()....");
            await SimpleTypeValueValidTest(new TrueFalseBlankValue(maxValue).Clone() as TrueFalseBlankValue, maxValue, maxValue == true ? validValueTrue : validValueFalse);

            Console.WriteLine("Set Value with Min value and testing....");
            var objA = new TrueFalseBlankValue();
            objA.Value = minValue;
            await SimpleTypeValueValidTest(objA, minValue, minValue == true ? validValueTrue : validValueFalse);

            Console.WriteLine("Set InnerText with Min value and testing...");
            var objB = new TrueFalseBlankValue();
            objB.InnerText = minValue.ToString().ToLower(); // True -> true, False -> false
            await SimpleTypeValueValidTest(objB, minValue, minValue.ToString().ToLower());

            Console.WriteLine("Implicit Int Operator with Min value and testing...");
            objB = minValue;
            await SimpleTypeValueValidTest(objB, minValue, minValue == true ? validValueTrue : validValueFalse);

            Console.WriteLine("Explicit TrueFalseBlankValue conversion with value {0} and testing", validValue);
            objB = TrueFalseBlankValue.FromBoolean(validValue);
            await Assert.That(TrueFalseBlankValue.ToBoolean(objB)).IsEqualTo(validValue);

            Console.WriteLine("Constructing with another instance with valid value...");
            objA = new TrueFalseBlankValue(validValue);
            await SimpleTypeValueValidTest(new TrueFalseBlankValue(objA), validValue, validValue == true ? validValueTrue : validValueFalse);

            Console.WriteLine("Verifying equality...");
            objA = new TrueFalseBlankValue(validValue);
            objB = new TrueFalseBlankValue(validValue);
            await Assert.That(objA.Equals(objB)).IsTrue();

            objA = new TrueFalseBlankValue(validValue);
            objB = objA;
            await Assert.That(object.ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
            await Assert.That(object.Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

            Console.WriteLine("Setting InnerText as special value and testing...");
            objA = new TrueFalseBlankValue();
            objA.InnerText = validValuef;
            await SimpleTypeValueValidTest(objA, false, validValuef);
            objA.InnerText = validValuet;
            await SimpleTypeValueValidTest(objA, true, validValuet);
            objA.InnerText = validValueFalse;
            await SimpleTypeValueValidTest(objA, false, validValueFalse);
            objA.InnerText = validValueTrue;
            await SimpleTypeValueValidTest(objA, true, validValueTrue);
            objA.InnerText = validValueBlank;
            await SimpleTypeValueValidTest(objA, false, validValueBlank);

            Console.WriteLine("ErrorHandling: Constructing with another instance of null...");
            objA = null;
            objB = null;
            await InvalidOperation(objA, objB, (a, b) => { b = new TrueFalseBlankValue(a); return Task.CompletedTask; });

            Console.WriteLine("ErrorHandling: Implicit Int operator on null reference...");
            objA = null;
            TrueFalseBlankValue val = validValue;
            val = objA;
            if (val is null)
            {
                Console.WriteLine("implicit string operator on null reference returned null, as expected.");
            }
            else
            {
                Assert.Fail("Implicit string operator on null reference return NON-null.");
            }

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValueFalse);
            objA = new TrueFalseBlankValue();
            objA.InnerText = invalidValueFalse;
            await InvalidOperation(objA, invalidValueFalse, (a, b) => ActionOfCompare1(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValueTrue);
            objA = new TrueFalseBlankValue();
            objA.InnerText = invalidValueTrue;
            await InvalidOperation(objA, invalidValueTrue, (a, b) => ActionOfCompare1(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValue);
            objA = new TrueFalseBlankValue();
            objA.InnerText = invalidValue;
            await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare1(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValue2);
            objA = new TrueFalseBlankValue();
            objA.InnerText = invalidValue2;
            await InvalidOperation(objA, invalidValue2, (a, b) => ActionOfCompare1(a, b));

            Console.WriteLine("ErrorHandling: Set InnerText with invalid value {0}...", invalidValue3);
            objA = new TrueFalseBlankValue();
            objA.InnerText = invalidValue3;
            await InvalidOperation(objA, invalidValue3, (a, b) => ActionOfCompare1(a, b));
        }

        private async Task SimpleTypeValueValidTest(OpenXmlSimpleType oxObj, bool expectedValue, string expectedText)
        {
            Console.WriteLine("Entering Non-Generic Test Method...");

            var val = expectedValue;

            if (oxObj.GetType() == typeof(OnOffValue))
            {
                val = (oxObj as OnOffValue).Value;
            }
            else if (oxObj.GetType() == typeof(TrueFalseBlankValue))
            {
                val = (oxObj as TrueFalseBlankValue).Value;
            }
            else
            {
                throw new ArgumentException("input is not an OnOffValue or a TrueFalseBlankValue!!!", nameof(oxObj));
            }

            var stringValue = oxObj.InnerText;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj.ToString();
            await Assert.That(stringValue).IsEqualTo(expectedText);

            await Assert.That(oxObj.HasValue).IsTrue().Because(string.Format("{0} with valid value has NO value.", oxObj.GetType().Name));
            await Assert.That(val.Equals(expectedValue)).IsTrue().Because(string.Format("Property Value {0} does NOT equal to expected {1}.", val, expectedValue));

            await Assert.That(val.Equals(expectedValue)).IsTrue().Because(string.Format("{0} operator result {1} does NOT equal to expected {2}.", typeof(OpenXmlSimpleType).Name, val, expectedValue));

            Console.WriteLine("Leaving Non-Generic Test Method...");
        }

        private async Task SimpleTypeValueValidTest(TrueFalseBlankValue oxObj, bool expectedValue, string expectedText)
        {
            Console.WriteLine("Entering Non-Generic Test Method...");

            var stringValue = oxObj.InnerText;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj;
            await Assert.That(stringValue).IsEqualTo(expectedText);

            stringValue = oxObj.ToString();
            await Assert.That(stringValue).IsEqualTo(expectedText);

            await Assert.That(oxObj.HasValue).IsTrue().Because(string.Format("{0} with valid value has NO value.", oxObj.GetType().Name));
            await Assert.That(oxObj.Value.Equals(expectedValue)).IsTrue().Because(string.Format("Property Value {0} does NOT equal to expected {1}.", oxObj.Value, expectedValue));

            var val = oxObj.Value;
            await Assert.That(val.Equals(expectedValue)).IsTrue().Because(string.Format("{0} operator result {1} does NOT equal to expected {2}.", typeof(OpenXmlSimpleType).Name, val, expectedValue));

            Console.WriteLine("Leaving Non-Generic Test Method...");
        }

        private async Task InvalidOperation<T>(
            OnOffValue a, T expectedValue,
            Func<OnOffValue, T, Task> action)
        {
            try
            {
                await action(a, expectedValue);
                Assert.Fail("Action executed without any exception.");
            }
            catch (Exception e)
            {
                Console.WriteLine($"Warning: {e.ToString()}");
                Console.WriteLine("Expected {0} Caught!", e.GetType().Name);
            }
        }

        private async Task InvalidOperation<T>(
          TrueFalseBlankValue a, T expectedValue,
          Func<TrueFalseBlankValue, T, Task> action)
        {
            try
            {
                await action(a, expectedValue);
                Assert.Fail("Action executed without any exception.");
            }
            catch (Exception e)
            {
                Console.WriteLine($"Warning: {e.ToString()}");
                Console.WriteLine("Expected {0} Caught!", e.GetType().Name);
            }
        }

        private async Task ActionOfCompare1<T>(OnOffValue a, T expectedValue)
        {
            Console.WriteLine(string.Format("ObjectA {0} value.", a.HasValue ? "HAS" : "has NO"));
            await Assert.That(expectedValue.ToString().Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
            await Assert.That(expectedValue.Equals(a.Value)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
        }

        private async Task ActionOfCompare1<T>(TrueFalseBlankValue a, T expectedValue)
        {
            Console.WriteLine(string.Format("ObjectA {0} value.", a.HasValue ? "HAS" : "has NO"));
            await Assert.That(expectedValue.ToString().Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
            await Assert.That(expectedValue.Equals(a.Value)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
        }

        #endregion

    }
}
