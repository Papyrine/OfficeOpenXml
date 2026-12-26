// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests;

// OpenXmlSimpleType
//   OfficeOpenXml.EnumValue<T>
//   OfficeOpenXml.ListValue<T>
//   OfficeOpenXml.StringValue
//   OfficeOpenXml.Base64BinaryValue
//   OfficeOpenXml.HexBinaryValue
//   OfficeOpenXml.OpenXmlSimpleValue<T>
public class OpenXmlSimpleTypeTest : OpenXmlDomTestBase
{
    #region EnumValue

    [Test]
    public async Task EnumValueTest()
    {
        var tablecellmar = new TableCellMarginDefault();
        tablecellmar.AppendChild(new LeftMargin());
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

        var expectedText = defaultValue.ToString();
        var defaultObj = default(EnumValue<HeaderFooterValues>);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new(validValue), validValue, validString0);

        await SimpleValueValidTest(new(validValue0i), validValue0i, validString0);

        var clone = new EnumValue<HeaderFooterValues>(validValue1).Clone();
        await SimpleValueValidTest((EnumValue<HeaderFooterValues>) clone, validValue1, validString1);  // O14: 253869

        var objA = new EnumValue<HeaderFooterValues>();
        objA.Value = validValue2;
        await SimpleValueValidTest(objA, validValue2, validString2);

        var objB = new EnumValue<HeaderFooterValues>();
        objB.InnerText = validString0;
        await SimpleValueValidTest(objB, validValue, validString0);

        objB = new();
        objB.InnerText = validString1;
        await SimpleValueValidTest(objB, validValue1, validString1);

        objB = new();
        objB.InnerText = validString2.ToString();
        await SimpleValueValidTest(objB, validValue2, validString2.ToString());

        objB = validValue;
        await SimpleValueValidTest(objB, validValue, validString0);

        objA = new(validValue);
        await SimpleValueValidTest(new(objA), validValue, validString0); // O14: 253871

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        try
        {
            objA = new(invalidValue3i);
            await InvalidOperation(objA, invalidValue3i, (a, expectedValue) => ActionOfCompare(a, expectedValue));  // O14: 253876
        }
        catch (ArgumentOutOfRangeException)
        {
            // Rejecting the value is also valid
        }

        try
        {
            objA = new();
            objA.Value = invalidValue3i;
            await InvalidOperation(objA, invalidValue3i, (a, expectedValue) => ActionOfCompare(a, expectedValue));  // O14: 253876
        }
        catch (ArgumentOutOfRangeException)
        {
            // Rejecting the value is also valid
        }

        objA = null;
        objB = null;
        await InvalidOperation(objA!, objB, (a, expectedValue) => { expectedValue = new(a); return Task.CompletedTask; });

        objA = null;
        var val = default(HeaderFooterValues);
        await InvalidOperation(objA!, val, (a, expectedValue) => { expectedValue = a; return Task.CompletedTask; });

        objA = new();
        objA.InnerText = invalidNum0;
        await InvalidOperation(objA, invalidNum0, (a, expectedValue) => ActionOfCompare(a, expectedValue));

        objA = new();
        objA.InnerText = invalidNum1;
        await InvalidOperation(objA, invalidNum1, (a, expectedValue) => ActionOfCompare(a, expectedValue));

        objA = new();
        objA.InnerText = invalidNum2;
        await InvalidOperation(objA, invalidNum2, (a, expectedValue) => ActionOfCompare(a, expectedValue));

        objA = new();
        objA.InnerText = invalidNum3;
        await InvalidOperation(objA, invalidNum3, (a, expectedValue) => ActionOfCompare(a, expectedValue));

        objA = new();
        objA.InnerText = invalidNum10;
        await InvalidOperation(objA, invalidNum10, (a, expectedValue) => ActionOfCompare(a, expectedValue));

        objA = new();
        objA.InnerText = invalidString0;
        await InvalidOperation(objA, invalidString0, (a, expectedValue) => ActionOfCompare(a, expectedValue));

        objA = new();
        objA.InnerText = invalidString1;
        await InvalidOperation(objA, invalidString1, (a, expectedValue) => ActionOfCompare(a, expectedValue));

        objA = new();
        objA.InnerText = invalidString2;
        await InvalidOperation(objA, invalidString2, (a, expectedValue) => ActionOfCompare(a, expectedValue));
    }

    async Task InvalidOperation<T1, T2>(EnumValue<T1> a, T2 expectedValue, Func<EnumValue<T1>, T2, Task> action)
        where T1 : struct, IEnumValue, IEnumValueFactory<T1> =>
        await Assert.That(() => action(a, expectedValue)).Throws<Exception>();

    async Task ActionOfCompare<T1, T2>(EnumValue<T1> a, T2 expectedValue)
        where T1 : struct, IEnumValue, IEnumValueFactory<T1>
    {
        await Assert.That(expectedValue!.Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
        await Assert.That(expectedValue.Equals(a.Value)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
    }

    async Task SimpleValueValidTest<T>(EnumValue<T> oxObj, T expectedValue, string expectedText)
        where T : struct, IEnumValue, IEnumValueFactory<T>
    {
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
        specialValue.Add(new(string.Empty));
        specialValue.AddRange(validValue);

        var expectedText = defaultValue;
        var defaultObj = default(ListValue<StringValue>);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest1(new(validValue), validValue, validString);

        await SimpleValueValidTest1((ListValue<StringValue>) new ListValue<StringValue>(validValue).Clone(), validValue, validString);

        var objB = new ListValue<StringValue>();
        objB.InnerText = validString;
        await SimpleValueValidTest1(objB, validValue, validString);

        var objA = new ListValue<StringValue>(validValue);
        await SimpleValueValidTest1(new(objA), validValue, validString);

        await SimpleValueValidTest1(new(specialValue), specialValue, specialString);

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(Equals(objA, objB)).IsFalse().Because("Two instances with same value but constructed separated are Equal.");
        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        objB = null;
        await InvalidOperation(objA!, objB, (a, b) => { b = new(a); return Task.CompletedTask; });
    }

    async Task InvalidOperation<T1, T2>(ListValue<T1> a, T2 b, Func<ListValue<T1>, T2, Task> action)
        where T1 : OpenXmlSimpleType, new() =>
        await Assert.That(() => action(a, b)).Throws<Exception>();

    async Task InvalidOperation<T1, T2, T3>(ListValue<T1> a, T2 b, T3 c, Func<ListValue<T1>, T2, T3, Task> action)
        where T1 : OpenXmlSimpleType, new() =>
        await Assert.That(() => action(a, b, c)).Throws<Exception>();

    async Task ActionOfCompare1<T1>(ListValue<T1> a, IEnumerable<T1> expectedValue, string expectedText)
        where T1 : OpenXmlSimpleType, new()
    {
        await Assert.That(expectedText.Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
        await Assert.That(IsSequenceEqual(a.Items, expectedValue)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
    }

    async Task SimpleValueValidTest1<T>(ListValue<T> oxObj, IEnumerable<T> expectedValue, string expectedText)
        where T : OpenXmlSimpleType, new()
    {
        var stringValue = oxObj.InnerText;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj.ToString();
        await Assert.That(stringValue).IsEqualTo(expectedText);

        await Assert.That(oxObj.HasValue).IsTrue().Because(string.Format("{0} with valid value has NO value.", oxObj.GetType().Name));
        await Assert.That(IsSequenceEqual(oxObj.Items, expectedValue)).IsTrue().Because(string.Format("Property Items {0} does NOT equal to expected {1}.", oxObj.Items, expectedValue));
    }

    bool IsSequenceEqual<T1>(ICollection<T1> items, IEnumerable<T1> listB)
        where T1 : OpenXmlSimpleType, new()
    {
        ArgumentNullException.ThrowIfNull(items);
        ArgumentNullException.ThrowIfNull(listB);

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

        var expectedText = defaultValue;
        var defaultObj = default(StringValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest1(new StringValue(validValue), validValue, validValue.ToString());

        await SimpleValueValidTest1((StringValue) new StringValue(validValue).Clone(), validValue, validValue.ToString());

        var objA = new StringValue();
        objA.Value = validValue;
        await SimpleValueValidTest1(objA, validValue, validValue.ToString());

        var objB = new StringValue();
        objB.InnerText = validValue.ToString();
        await SimpleValueValidTest1(objB, validValue, validValue.ToString());

        await SimpleValueValidTest1(new StringValue(specialString2), specialString2, specialString2.ToString());

        objB = new();
        objB.InnerText = specialString.ToString();
        await SimpleValueValidTest1(objB, specialString, specialString.ToString());

        objB = new();
        objB.InnerText = specialString3.ToString();
        await SimpleValueValidTest1(objB, specialString3, specialString3.ToString());

        objB = validValue;
        await SimpleValueValidTest1(objB, validValue, validValue.ToString());

        objA = new(validValue);
        await SimpleValueValidTest1(new StringValue(objA), validValue, validValue.ToString());

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        var val = string.Empty;
        val = objA;
        if (val is not null)
        {
            Assert.Fail("Implicit string operator on null reference return NON-null.");
        }
    }

    async Task InvalidOperation<T>(
        StringValue a, T expectedValue,
        Func<StringValue, T, Task> action) =>
        await Assert.That(() => action(a, expectedValue)).Throws<Exception>();

    async Task ActionOfCompare1<T>(StringValue a, T expectedValue)
    {
        await Assert.That(expectedValue!.Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
        await Assert.That(expectedValue.Equals(a.Value)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
    }

    async Task SimpleValueValidTest1(StringValue oxObj, string expectedValue, string expectedText)
    {
        var stringValue = oxObj.InnerText;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj.ToString();
        await Assert.That(stringValue).IsEqualTo(expectedText);

        await Assert.That(oxObj.HasValue).IsTrue().Because(string.Format("{0} with valid value has NO value.", oxObj.GetType().Name));
        await Assert.That(oxObj.Value!.Equals(expectedValue)).IsTrue().Because(string.Format("Property Value {0} does NOT equal to expected {1}.", oxObj.Value, expectedValue));

        string? val = oxObj as OpenXmlSimpleType;
        await Assert.That(val!.Equals(expectedValue)).IsTrue().Because(string.Format("{0} operator result {1} does NOT equal to expected {2}.", typeof(OpenXmlSimpleType).Name, val, expectedValue));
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

        var expectedText = defaultValue;
        var defaultObj = default(Base64BinaryValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest1(new(validValue), validValue, validValue.ToString());

        await SimpleValueValidTest1((Base64BinaryValue) new Base64BinaryValue(validValue).Clone(), validValue, validValue.ToString());

        var objA = new Base64BinaryValue();
        objA.Value = validValue;
        await SimpleValueValidTest1(objA, validValue, validValue.ToString());

        var objB = new Base64BinaryValue();
        objB.InnerText = validValue.ToString();
        await SimpleValueValidTest1(objB, validValue, validValue.ToString());

        await SimpleValueValidTest1(new(specialString2), specialString2, specialString2.ToString());

        objB = new();
        objB.InnerText = specialString.ToString();
        await SimpleValueValidTest1(objB, specialString, specialString.ToString());

        objB = new();
        objB.InnerText = specialString3.ToString();
        await SimpleValueValidTest1(objB, specialString3, specialString3.ToString());

        objB = validValue;
        await SimpleValueValidTest1(objB, validValue, validValue.ToString());

        objB = Base64BinaryValue.FromString(validValue);
        await Assert.That(Base64BinaryValue.ToString(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest1(new(objA), validValue, validValue.ToString());

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        // Unlike the other types, copying null doesn't throw
        objA = null;
        await Assert.That(new Base64BinaryValue(objA!).HasValue).IsFalse();
    }

    async Task ActionOfCompare1<T>(Base64BinaryValue a, T expectedValue)
    {
        await Assert.That(expectedValue!.Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
        await Assert.That(expectedValue.Equals(a.Value)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
    }

    async Task SimpleValueValidTest1(Base64BinaryValue oxObj, string expectedValue, string expectedText)
    {
        var stringValue = oxObj.InnerText;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj.ToString();
        await Assert.That(stringValue).IsEqualTo(expectedText);

        await Assert.That(oxObj.HasValue).IsTrue().Because(string.Format("{0} with valid value has NO value.", oxObj.GetType().Name));
        await Assert.That(oxObj.Value!.Equals(expectedValue)).IsTrue().Because(string.Format("Property Value {0} does NOT equal to expected {1}.", oxObj.Value, expectedValue));

        string? val = oxObj as OpenXmlSimpleType;
        await Assert.That(val!.Equals(expectedValue)).IsTrue().Because(string.Format("{0} operator result {1} does NOT equal to expected {2}.", typeof(OpenXmlSimpleType).Name, val, expectedValue));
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

        var expectedText = defaultValue;
        var defaultObj = default(HexBinaryValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new(validValue), validValue, validValue.ToString());

        await SimpleValueValidTest((HexBinaryValue) new HexBinaryValue(validValue).Clone(), validValue, validValue.ToString());

        var objA = new HexBinaryValue();
        objA.Value = validValue;
        await SimpleValueValidTest(objA, validValue, validValue.ToString());

        var objB = new HexBinaryValue();
        objB.InnerText = validValue.ToString();
        await SimpleValueValidTest(objB, validValue, validValue.ToString());

        await SimpleValueValidTest(new(specialString2), specialString2, specialString2.ToString());

        objB = new();
        objB.InnerText = specialString.ToString();
        await SimpleValueValidTest(objB, specialString, specialString.ToString());

        objB = new();
        objB.InnerText = specialString3.ToString();
        await SimpleValueValidTest(objB, specialString3, specialString3.ToString());

        objB = validValue;
        await SimpleValueValidTest(objB, validValue, validValue.ToString());

        objB = HexBinaryValue.FromString(validValue);
        await Assert.That(HexBinaryValue.ToString(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest(new(objA), validValue, validValue.ToString());

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        objB = null;
        await InvalidOperation(objA!, objB, (a, expectedValue) => { expectedValue = new(a); return Task.CompletedTask; });
    }

    async Task InvalidOperation<T>(
        HexBinaryValue a, T expectedValue,
        Func<HexBinaryValue, T, Task> action) =>
        await Assert.That(() => action(a, expectedValue)).Throws<Exception>();

    async Task SimpleValueValidTest(HexBinaryValue oxObj, string expectedValue, string expectedText)
    {
        var stringValue = oxObj.InnerText;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj.ToString();
        await Assert.That(stringValue).IsEqualTo(expectedText);

        await Assert.That(oxObj.HasValue).IsTrue().Because(string.Format("{0} with valid value has NO value.", oxObj.GetType().Name));
        await Assert.That(oxObj.Value!.Equals(expectedValue)).IsTrue().Because(string.Format("Property Value {0} does NOT equal to expected {1}.", oxObj.Value, expectedValue));

        string? val = oxObj as OpenXmlSimpleType;
        await Assert.That(val!.Equals(expectedValue)).IsTrue().Because(string.Format("{0} operator result {1} does NOT equal to expected {2}.", typeof(OpenXmlSimpleType).Name, val, expectedValue));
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

        await SimpleTypeValueValidTest(new OnOffValue(maxValue), maxValue, maxValue == true ? validValueTrue : validValueFalse);

        await SimpleTypeValueValidTest((OnOffValue) new OnOffValue(maxValue).Clone(), maxValue, maxValue == true ? validValueTrue : validValueFalse);

        var objA = new OnOffValue();
        objA.Value = minValue;
        await SimpleTypeValueValidTest(objA, minValue, minValue == true ? validValueTrue : validValueFalse);

        var objB = new OnOffValue();
        objB.InnerText = minValue.ToString().ToLower(); // True -> true, False -> false
        await SimpleTypeValueValidTest(objB, minValue, minValue.ToString().ToLower());

        objB = minValue;
        await SimpleTypeValueValidTest(objB, minValue, minValue == true ? validValueTrue : validValueFalse);

        objB = OnOffValue.FromBoolean(validValue);
        await Assert.That(OnOffValue.ToBoolean(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleTypeValueValidTest(new OnOffValue(objA), validValue, validValue == true ? validValueTrue : validValueFalse);

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = new();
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

        objA = null;
        objB = null;
        await InvalidOperation(objA!, objB, (a, b) => { b = new(a); return Task.CompletedTask; });

        objA = null;
        OnOffValue? val = validValue;
        val = objA;
        if (val is not null)
        {
            Assert.Fail("Implicit string operator on null reference return NON-null.");
        }

        objA = new();
        objA.InnerText = invalidValueFalse;
        await InvalidOperation(objA, invalidValueFalse, (a, b) => ActionOfCompare1(a, b));

        objA = new();
        objA.InnerText = invalidValueTrue;
        await InvalidOperation(objA, invalidValueTrue, (a, b) => ActionOfCompare1(a, b));

        objA = new();
        objA.InnerText = invalidValue;
        await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare1(a, b));

        objA = new();
        objA.InnerText = invalidValue2;
        await InvalidOperation(objA, invalidValue2, (a, b) => ActionOfCompare1(a, b));

        objA = new();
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

        await SimpleTypeValueValidTest(new(maxValue), maxValue, maxValue == true ? validValueTrue : validValueFalse);

        await SimpleTypeValueValidTest((TrueFalseBlankValue) new TrueFalseBlankValue(maxValue).Clone(), maxValue, maxValue == true ? validValueTrue : validValueFalse);

        var objA = new TrueFalseBlankValue();
        objA.Value = minValue;
        await SimpleTypeValueValidTest(objA, minValue, minValue == true ? validValueTrue : validValueFalse);

        var objB = new TrueFalseBlankValue();
        objB.InnerText = minValue.ToString().ToLower(); // True -> true, False -> false
        await SimpleTypeValueValidTest(objB, minValue, minValue.ToString().ToLower());

        objB = minValue;
        await SimpleTypeValueValidTest(objB, minValue, minValue == true ? validValueTrue : validValueFalse);

        objB = TrueFalseBlankValue.FromBoolean(validValue);
        await Assert.That(TrueFalseBlankValue.ToBoolean(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleTypeValueValidTest(new(objA), validValue, validValue == true ? validValueTrue : validValueFalse);

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = new();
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

        objA = null;
        objB = null;
        await InvalidOperation(objA!, objB, (a, b) => { b = new(a); return Task.CompletedTask; });

        objA = null;
        TrueFalseBlankValue? val = validValue;
        val = objA;
        if (val is not null)
        {
            Assert.Fail("Implicit string operator on null reference return NON-null.");
        }

        objA = new();
        objA.InnerText = invalidValueFalse;
        await InvalidOperation(objA, invalidValueFalse, (a, b) => ActionOfCompare1(a, b));

        objA = new();
        objA.InnerText = invalidValueTrue;
        await InvalidOperation(objA, invalidValueTrue, (a, b) => ActionOfCompare1(a, b));

        objA = new();
        objA.InnerText = invalidValue;
        await InvalidOperation(objA, invalidValue, (a, b) => ActionOfCompare1(a, b));

        objA = new();
        objA.InnerText = invalidValue2;
        await InvalidOperation(objA, invalidValue2, (a, b) => ActionOfCompare1(a, b));

        objA = new();
        objA.InnerText = invalidValue3;
        await InvalidOperation(objA, invalidValue3, (a, b) => ActionOfCompare1(a, b));
    }

    async Task SimpleTypeValueValidTest(OpenXmlSimpleType oxObj, bool expectedValue, string expectedText)
    {
        var val = expectedValue;

        if (oxObj.GetType() == typeof(OnOffValue))
        {
            val = ((OnOffValue) oxObj).Value;
        }
        else if (oxObj.GetType() == typeof(TrueFalseBlankValue))
        {
            val = ((TrueFalseBlankValue) oxObj).Value;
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
    }

    async Task SimpleTypeValueValidTest(TrueFalseBlankValue oxObj, bool expectedValue, string expectedText)
    {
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
    }

    async Task InvalidOperation<T>(
        OnOffValue a, T expectedValue,
        Func<OnOffValue, T, Task> action) =>
        await Assert.That(() => action(a, expectedValue)).Throws<Exception>();

    async Task InvalidOperation<T>(
      TrueFalseBlankValue a, T expectedValue,
      Func<TrueFalseBlankValue, T, Task> action) =>
        await Assert.That(() => action(a, expectedValue)).Throws<Exception>();

    async Task ActionOfCompare1<T>(OnOffValue a, T expectedValue)
    {
        await Assert.That(expectedValue!.ToString()!.Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
        await Assert.That(expectedValue.Equals(a.Value)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
    }

    async Task ActionOfCompare1<T>(TrueFalseBlankValue a, T expectedValue)
    {
        await Assert.That(expectedValue!.ToString()!.Equals(a.InnerText)).IsTrue().Because("Instance constructed with invalid value does NOT keep the text.");
        await Assert.That(expectedValue.Equals(a.Value)).IsTrue().Because("Instance constructed with invalid value CAN parse without error!");
    }

    #endregion

}
