// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml;
using OfficeOpenXml;

static class OpenXmlSimpleTypeExtensions
{
    static readonly Dictionary<Type, XmlQualifiedName> simpleTypeMapping = new()
    {
        { typeof(Base64BinaryValue), new("base64Binary", "http://www.w3.org/2001/XMLSchema") },
        { typeof(BooleanValue), new("Boolean") },
        { typeof(ByteValue), new("Byte") },
        { typeof(DateTimeValue), new("DateTime") },
        { typeof(DecimalValue), new("Decimal") },
        { typeof(DoubleValue), new("Double") },
        { typeof(HexBinaryValue), new("hexBinary", "http://www.w3.org/2001/XMLSchema") },
        { typeof(Int16Value), new("Int16") },
        { typeof(Int32Value), new("Int32") },
        { typeof(Int64Value), new("Int64") },
        { typeof(IntegerValue), new("integer", "http://www.w3.org/2001/XMLSchema") },
        { typeof(OnOffValue), new("OnOff") },
        { typeof(SByteValue), new("SByte") },
        { typeof(SingleValue), new("Single") },
        { typeof(StringValue), new("string") },
        { typeof(TrueFalseBlankValue), new("TrueFalseBlank") },
        { typeof(TrueFalseValue), new("TrueFalse") },
        { typeof(UInt16Value), new("UInt16") },
        { typeof(UInt32Value), new("UInt32") },
        { typeof(UInt64Value), new("UInt64") },
    };

    public static XmlQualifiedName GetSimpleTypeQualifiedName(this Type type)
    {
        if (type is not null && simpleTypeMapping.TryGetValue(type, out var value))
        {
            return value;
        }

        return XmlQualifiedName.Empty;
    }

    public static XmlQualifiedName GetSimpleTypeQualifiedName(this ReadOnlyArray<IValidator> validators, Type type)
    {
        foreach (var validator in validators)
        {
            if (validator is INameProvider nameProvider && nameProvider.QName is XmlQualifiedName qname)
            {
                return qname;
            }
        }

        return type.GetSimpleTypeQualifiedName();
    }
}
