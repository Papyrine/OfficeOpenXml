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

        var defaultObj = default(EnumValue<HeaderFooterValues>);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new(validValue), validValue, validString0);

        await SimpleValueValidTest(new(validValue0i), validValue0i, validString0);

        var clone = new EnumValue<HeaderFooterValues>(validValue1).Clone();
        await SimpleValueValidTest((EnumValue<HeaderFooterValues>) clone, validValue1, validString1);  // O14: 253869

        var objA = new EnumValue<HeaderFooterValues>
        {
            Value = validValue2
        };
        await SimpleValueValidTest(objA, validValue2, validString2);

        var objB = new EnumValue<HeaderFooterValues>
        {
            InnerText = validString0
        };
        await SimpleValueValidTest(objB, validValue, validString0);

        objB = new()
        {
            InnerText = validString1
        };
        await SimpleValueValidTest(objB, validValue1, validString1);

        objB = new()
        {
            InnerText = validString2
        };
        await SimpleValueValidTest(objB, validValue2, validString2);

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

        await Assert.That(() => new EnumValue<HeaderFooterValues>(invalidValue3i)).Throws<ArgumentOutOfRangeException>();

        objA = new();
        await Assert.That(() => { objA.Value = invalidValue3i; }).Throws<ArgumentOutOfRangeException>();

        objA = null;
        await Assert.That(() => new EnumValue<HeaderFooterValues>(objA!)).Throws<ArgumentNullException>();

        objA = null;
        await Assert.That(() => { _ = (HeaderFooterValues) objA!; }).Throws<InvalidOperationException>();

        objA = new()
        {
            InnerText = invalidNum0
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidNum0);

        objA = new()
        {
            InnerText = invalidNum1
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidNum1);

        objA = new()
        {
            InnerText = invalidNum2
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidNum2);

        objA = new()
        {
            InnerText = invalidNum3
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidNum3);

        objA = new()
        {
            InnerText = invalidNum10
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidNum10);

        objA = new()
        {
            InnerText = invalidString0
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidString0);

        objA = new()
        {
            InnerText = invalidString1
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidString1);

        objA = new()
        {
            InnerText = invalidString2
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidString2);
    }

    static async Task SimpleValueValidTest<T>(EnumValue<T> oxObj, T expectedValue, string expectedText)
        where T : struct, IEnumValue, IEnumValueFactory<T>
    {
        var stringValue = oxObj.InnerText;
        await Assert.That(stringValue).IsNotNull();
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj.ToString();
        await Assert.That(stringValue).IsEqualTo(expectedText);

        await Assert.That(oxObj.HasValue).IsTrue().Because($"{oxObj.GetType().Name} with valid value has NO value.");
        await Assert.That(oxObj.Value.Equals(expectedValue)).IsTrue().Because($"Property Value {oxObj.Value} does NOT equal to expected {expectedValue}.");

        T val = oxObj;
        await Assert.That(val.Equals(expectedValue)).IsTrue().Because($"{typeof(T).Name} operator result {val} does NOT equal to expected {expectedValue}.");
    }

    #endregion EnumValue

    #region ListValue
    [Test]
    public async Task ListValueTest()
    {
        // String, Int32, UInt32, Boolean used as T in OpenXml SDK
        var validString = "Normal String Content";
        var validValue = validString.Split().Select(_ => new StringValue(_)).ToList();
        var specialString = validString + " " + string.Empty + " " + validString;
        List<StringValue> specialValue = [.. validValue, new(string.Empty), .. validValue];

        var defaultObj = default(ListValue<StringValue>);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest1(new(validValue), validValue, validString);

        await SimpleValueValidTest1((ListValue<StringValue>) new ListValue<StringValue>(validValue).Clone(), validValue, validString);

        var objB = new ListValue<StringValue>
        {
            InnerText = validString
        };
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
        await Assert.That(() => new ListValue<StringValue>(objA!)).Throws<ArgumentNullException>();
    }

    static async Task SimpleValueValidTest1<T>(ListValue<T> oxObj, List<T> expectedValue, string expectedText)
        where T : OpenXmlSimpleType, new()
    {
        var stringValue = oxObj.InnerText;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj.ToString();
        await Assert.That(stringValue).IsEqualTo(expectedText);

        await Assert.That(oxObj.HasValue).IsTrue().Because($"{oxObj.GetType().Name} with valid value has NO value.");
        await Assert.That(IsSequenceEqual(oxObj.Items, expectedValue)).IsTrue().Because($"Property Items {oxObj.Items} does NOT equal to expected {expectedValue}.");
    }

    static bool IsSequenceEqual<T1>(ICollection<T1> items, IEnumerable<T1> listB)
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
        var validValue = "Normal String Content";
        var specialString = "</pPr>";
        var specialString2 = "</w:pPr>";
        var specialString3 = string.Empty;

        var defaultObj = default(StringValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest1(new StringValue(validValue), validValue, validValue);

        await SimpleValueValidTest1((StringValue) new StringValue(validValue).Clone(), validValue, validValue);

        var objA = new StringValue
        {
            Value = validValue
        };
        await SimpleValueValidTest1(objA, validValue, validValue);

        var objB = new StringValue
        {
            InnerText = validValue
        };
        await SimpleValueValidTest1(objB, validValue, validValue);

        await SimpleValueValidTest1(new StringValue(specialString2), specialString2, specialString2);

        objB = new()
        {
            InnerText = specialString
        };
        await SimpleValueValidTest1(objB, specialString, specialString);

        objB = new()
        {
            InnerText = specialString3
        };
        await SimpleValueValidTest1(objB, specialString3, specialString3);

        objB = validValue;
        await SimpleValueValidTest1(objB, validValue, validValue);

        objA = new(validValue);
        await SimpleValueValidTest1(new StringValue(objA), validValue, validValue);

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        string? val = objA;
        if (val is not null)
        {
            Assert.Fail("Implicit string operator on null reference return NON-null.");
        }
    }

    static async Task SimpleValueValidTest1(StringValue oxObj, string expectedValue, string expectedText)
    {
        var stringValue = oxObj.InnerText;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj.ToString();
        await Assert.That(stringValue).IsEqualTo(expectedText);

        await Assert.That(oxObj.HasValue).IsTrue().Because($"{oxObj.GetType().Name} with valid value has NO value.");
        await Assert.That(oxObj.Value!.Equals(expectedValue)).IsTrue().Because($"Property Value {oxObj.Value} does NOT equal to expected {expectedValue}.");

        string? val = oxObj as OpenXmlSimpleType;
        await Assert.That(val!.Equals(expectedValue)).IsTrue().Because($"{nameof(OpenXmlSimpleType)} operator result {val} does NOT equal to expected {expectedValue}.");
    }
    #endregion StringValue

    #region Base64BinaryValue
    [Test]
    public async Task Base64BinaryValueTest()
    {
        var validValue = "Normal String Content";
        var specialString = "</pPr>";
        var specialString2 = "</w:pPr>";
        var specialString3 = string.Empty;

        var defaultObj = default(Base64BinaryValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest1(new(validValue), validValue, validValue);

        await SimpleValueValidTest1((Base64BinaryValue) new Base64BinaryValue(validValue).Clone(), validValue, validValue);

        var objA = new Base64BinaryValue
        {
            Value = validValue
        };
        await SimpleValueValidTest1(objA, validValue, validValue);

        var objB = new Base64BinaryValue
        {
            InnerText = validValue
        };
        await SimpleValueValidTest1(objB, validValue, validValue);

        await SimpleValueValidTest1(new(specialString2), specialString2, specialString2);

        objB = new()
        {
            InnerText = specialString
        };
        await SimpleValueValidTest1(objB, specialString, specialString);

        objB = new()
        {
            InnerText = specialString3
        };
        await SimpleValueValidTest1(objB, specialString3, specialString3);

        objB = validValue;
        await SimpleValueValidTest1(objB, validValue, validValue);

        objB = Base64BinaryValue.FromString(validValue);
        await Assert.That(Base64BinaryValue.ToString(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest1(new(objA), validValue, validValue);

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        await Assert.That(() => new Base64BinaryValue(objA!)).Throws<ArgumentNullException>();
    }

    static async Task SimpleValueValidTest1(Base64BinaryValue oxObj, string expectedValue, string expectedText)
    {
        var stringValue = oxObj.InnerText;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj.ToString();
        await Assert.That(stringValue).IsEqualTo(expectedText);

        await Assert.That(oxObj.HasValue).IsTrue().Because($"{oxObj.GetType().Name} with valid value has NO value.");
        await Assert.That(oxObj.Value!.Equals(expectedValue)).IsTrue().Because($"Property Value {oxObj.Value} does NOT equal to expected {expectedValue}.");

        string? val = oxObj as OpenXmlSimpleType;
        await Assert.That(val!.Equals(expectedValue)).IsTrue().Because($"{nameof(OpenXmlSimpleType)} operator result {val} does NOT equal to expected {expectedValue}.");
    }
    #endregion Base64BinaryValue

    #region HexBinaryValue
    [Test]
    public async Task HexBinaryValueTest()
    {
        var validValue = "Normal String Content";
        var specialString = "</pPr>";
        var specialString2 = "</w:pPr>";
        var specialString3 = string.Empty;

        var defaultObj = default(HexBinaryValue);
        await Assert.That(defaultObj).IsNull();

        await SimpleValueValidTest(new(validValue), validValue, validValue);

        await SimpleValueValidTest((HexBinaryValue) new HexBinaryValue(validValue).Clone(), validValue, validValue);

        var objA = new HexBinaryValue
        {
            Value = validValue
        };
        await SimpleValueValidTest(objA, validValue, validValue);

        var objB = new HexBinaryValue
        {
            InnerText = validValue
        };
        await SimpleValueValidTest(objB, validValue, validValue);

        await SimpleValueValidTest(new(specialString2), specialString2, specialString2);

        objB = new()
        {
            InnerText = specialString
        };
        await SimpleValueValidTest(objB, specialString, specialString);

        objB = new()
        {
            InnerText = specialString3
        };
        await SimpleValueValidTest(objB, specialString3, specialString3);

        objB = validValue;
        await SimpleValueValidTest(objB, validValue, validValue);

        objB = HexBinaryValue.FromString(validValue);
        await Assert.That(HexBinaryValue.ToString(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleValueValidTest(new(objA), validValue, validValue);

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = null;
        await Assert.That(() => new HexBinaryValue(objA!)).Throws<ArgumentNullException>();
    }

    static async Task SimpleValueValidTest(HexBinaryValue oxObj, string expectedValue, string expectedText)
    {
        var stringValue = oxObj.InnerText;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj.ToString();
        await Assert.That(stringValue).IsEqualTo(expectedText);

        await Assert.That(oxObj.HasValue).IsTrue().Because($"{oxObj.GetType().Name} with valid value has NO value.");
        await Assert.That(oxObj.Value!.Equals(expectedValue)).IsTrue().Because($"Property Value {oxObj.Value} does NOT equal to expected {expectedValue}.");

        string? val = oxObj as OpenXmlSimpleType;
        await Assert.That(val!.Equals(expectedValue)).IsTrue().Because($"{nameof(OpenXmlSimpleType)} operator result {val} does NOT equal to expected {expectedValue}.");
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

        await SimpleTypeValueValidTest(new OnOffValue(maxValue), maxValue, maxValue ? validValueTrue : validValueFalse);

        await SimpleTypeValueValidTest((OnOffValue) new OnOffValue(maxValue).Clone(), maxValue, maxValue ? validValueTrue : validValueFalse);

        var objA = new OnOffValue
        {
            Value = minValue
        };
        await SimpleTypeValueValidTest(objA, minValue, minValue ? validValueTrue : validValueFalse);

        var objB = new OnOffValue
        {
            InnerText = minValue.ToString().ToLower() // True -> true, False -> false
        };
        await SimpleTypeValueValidTest(objB, minValue, minValue.ToString().ToLower());

        objB = minValue;
        await SimpleTypeValueValidTest(objB, minValue, minValue ? validValueTrue : validValueFalse);

        objB = OnOffValue.FromBoolean(validValue);
        await Assert.That(OnOffValue.ToBoolean(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleTypeValueValidTest(new OnOffValue(objA), validValue, validValue ? validValueTrue : validValueFalse);

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = new()
        {
            InnerText = validValue0
        };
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
        await Assert.That(() => new OnOffValue(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = objA;
        if (val is not null)
        {
            Assert.Fail("Implicit string operator on null reference return NON-null.");
        }

        objA = new()
        {
            InnerText = invalidValueFalse
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidValueFalse);

        objA = new()
        {
            InnerText = invalidValueTrue
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidValueTrue);

        objA = new()
        {
            InnerText = invalidValue
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidValue);

        objA = new()
        {
            InnerText = invalidValue2
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidValue2);

        objA = new()
        {
            InnerText = invalidValue3
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidValue3);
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

        await SimpleTypeValueValidTest(new(maxValue), maxValue, maxValue ? validValueTrue : validValueFalse);

        await SimpleTypeValueValidTest((TrueFalseBlankValue) new TrueFalseBlankValue(maxValue).Clone(), maxValue, maxValue ? validValueTrue : validValueFalse);

        var objA = new TrueFalseBlankValue
        {
            Value = minValue
        };
        await SimpleTypeValueValidTest(objA, minValue, minValue ? validValueTrue : validValueFalse);

        var objB = new TrueFalseBlankValue
        {
            InnerText = minValue.ToString().ToLower() // True -> true, False -> false
        };
        await SimpleTypeValueValidTest(objB, minValue, minValue.ToString().ToLower());

        objB = minValue;
        await SimpleTypeValueValidTest(objB, minValue, minValue ? validValueTrue : validValueFalse);

        objB = TrueFalseBlankValue.FromBoolean(validValue);
        await Assert.That(TrueFalseBlankValue.ToBoolean(objB)).IsEqualTo(validValue);

        objA = new(validValue);
        await SimpleTypeValueValidTest(new(objA), validValue, validValue ? validValueTrue : validValueFalse);

        objA = new(validValue);
        objB = new(validValue);
        await Assert.That(objA.Equals(objB)).IsTrue();

        objA = new(validValue);
        objB = objA;
        await Assert.That(ReferenceEquals(objA, objB)).IsTrue().Because("Assigned instance is NOT reference equal to original one.");
        await Assert.That(Equals(objA, objB)).IsTrue().Because("Assigned instance is NOT equal to original one.");

        objA = new()
        {
            InnerText = validValuef
        };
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
        await Assert.That(() => new TrueFalseBlankValue(objA!)).Throws<ArgumentNullException>();

        objA = null;
        var val = objA;
        if (val is not null)
        {
            Assert.Fail("Implicit string operator on null reference return NON-null.");
        }

        objA = new()
        {
            InnerText = invalidValueFalse
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidValueFalse);

        objA = new()
        {
            InnerText = invalidValueTrue
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidValueTrue);

        objA = new()
        {
            InnerText = invalidValue
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidValue);

        objA = new()
        {
            InnerText = invalidValue2
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidValue2);

        objA = new()
        {
            InnerText = invalidValue3
        };
        await OpenXmlSimpleValueTest.VerifyInvalid(objA, invalidValue3);
    }

    static async Task SimpleTypeValueValidTest(OpenXmlSimpleType oxObj, bool expectedValue, string expectedText)
    {
        bool val;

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

        await Assert.That(oxObj.HasValue).IsTrue().Because($"{oxObj.GetType().Name} with valid value has NO value.");
        await Assert.That(val.Equals(expectedValue)).IsTrue().Because($"Property Value {val} does NOT equal to expected {expectedValue}.");

        await Assert.That(val.Equals(expectedValue)).IsTrue().Because($"{nameof(OpenXmlSimpleType)} operator result {val} does NOT equal to expected {expectedValue}.");
    }

    static async Task SimpleTypeValueValidTest(TrueFalseBlankValue oxObj, bool expectedValue, string expectedText)
    {
        var stringValue = oxObj.InnerText;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj;
        await Assert.That(stringValue).IsEqualTo(expectedText);

        stringValue = oxObj.ToString();
        await Assert.That(stringValue).IsEqualTo(expectedText);

        await Assert.That(oxObj.HasValue).IsTrue().Because($"{oxObj.GetType().Name} with valid value has NO value.");
        await Assert.That(oxObj.Value.Equals(expectedValue)).IsTrue().Because($"Property Value {oxObj.Value} does NOT equal to expected {expectedValue}.");

        var val = oxObj.Value;
        await Assert.That(val.Equals(expectedValue)).IsTrue().Because($"{nameof(OpenXmlSimpleType)} operator result {val} does NOT equal to expected {expectedValue}.");
    }

    #endregion

}
