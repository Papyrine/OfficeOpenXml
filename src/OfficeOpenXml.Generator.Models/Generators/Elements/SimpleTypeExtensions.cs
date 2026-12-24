// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Generator;
using OfficeOpenXml.Generator.Models;

static class SimpleTypeExtensions
{
    const string stringValue = "StringValue";
    const string int32Value = "Int32Value";
    const string doubleValue = "DoubleValue";
    const string uint32Value = "UInt32Value";
    const string hexBinaryValue = "HexBinaryValue";
    const string trueFalseBlankValue = "TrueFalseBlankValue";
    const string base64BinaryValue = "Base64BinaryValue";
    const string booleanValue = "BooleanValue";
    const string dateTimeValue = "DateTimeValue";
    const string uInt64Value = "UInt64Value";
    const string integerValue = "IntegerValue";
    const string sByteValue = "SByteValue";
    const string uInt16Value = "UInt16Value";
    const string uInt32Value = "UInt32Value";
    const string decimalValue = "DecimalValue";
    const string singleValue = "SingleValue";
    const string byteValue = "ByteValue";
    const string int16Value = "Int16Value";
    const string int64Value = "Int64Value";

    static readonly Dictionary<string, string> mapping = new()
    {
        { "a:ST_Guid", stringValue },
        { "xsd:string", stringValue },
        { "c:ST_Xstring", stringValue },
        { "cdr:ST_MarkerCoordinate", doubleValue },
        { "wp:ST_PositionOffset", int32Value },
        { "xdr:ST_ColID", int32Value },
        { "a:ST_Coordinate", int64Value },
        { "a:ST_Percentage", int32Value },
        { "a:ST_PositivePercentage", int32Value },
        { "ask:ST_LineSketchSeed", uint32Value },
        { "b:ST_String255", stringValue },
        { "cppr:ST_PublishDate", stringValue },
        { "cx:CT_Formula", stringValue },
        { "cx:CT_NumericValue", doubleValue },
        { "cx:CT_StringValue", stringValue },
        { "cx:ST_AxisId", uint32Value },
        { "emma:CT_Literal", stringValue },
        { "inkml:CT_Annotation", stringValue },
        { "inkml:CT_Matrix", stringValue },
        { "inkml:CT_Table", stringValue },
        { "inkml:CT_Trace", stringValue },
        { "lp:CT_LongProp", stringValue },
        { "m:CT_Text", stringValue },
        { "msink:CT_Property", hexBinaryValue },
        { "o:ST_TrueFalseBlank", trueFalseBlankValue },
        { "oac:CT_ImgData", base64BinaryValue },
        { "vt:CT_Cf", base64BinaryValue },
        { "vt:CT_Vstream", base64BinaryValue },
        { "vt:ST_Clsid", stringValue },
        { "vt:ST_Cy", stringValue },
        { "vt:ST_Error", stringValue },
        { "w:CT_Base64BinaryText", base64BinaryValue },
        { "w:CT_Text", stringValue },
        { "x:CT_CellFormula", stringValue },
        { "x:CT_DefinedName", stringValue },
        { "x:CT_TableFormula", stringValue },
        { "x:CT_Xstring", stringValue },
        { "x:ST_Formula", stringValue },
        { "x:ST_Guid", stringValue },
        { "x:ST_Xstring", stringValue },
        { "x14:CT_DefinedNameArgumentDescription", stringValue },
        { "x14:CT_PivotEditValue", stringValue },
        { "xdr:ST_RowID", int32Value },
        { "xlrd:CT_RichValueFallback", stringValue },
        { "xlrd:CT_Value", stringValue },
        { "xlrd2:CT_ArrayValue", stringValue },
        { "xlrd2:CT_RichStylePropertyValue", stringValue },
        { "xlrd2:CT_SupportingPropertyBagArrayValue", stringValue },
        { "xlrd2:CT_SupportingPropertyBagValue", stringValue },
        { "xne:ST_Sqref", "ListValue<StringValue>" },
        { "xsd:anyURI", stringValue },
        { "xsd:base64Binary", base64BinaryValue },
        { "xsd:boolean", booleanValue },
        { "xsd:byte", sByteValue },
        { "xsd:dateTime", dateTimeValue },
        { "xsd:decimal", decimalValue },
        { "xsd:double", doubleValue },
        { "xsd:float", singleValue },
        { "xsd:int", int32Value },
        { "xsd:integer", integerValue },
        { "xsd:long", int64Value },
        { "xsd:nonNegativeInteger", integerValue },
        { "xsd:short", int16Value },
        { "xsd:unsignedByte", byteValue },
        { "xsd:unsignedInt", uint32Value },
        { "xsd:unsignedLong", uInt64Value },
        { "xsd:unsignedShort", uInt16Value },
        { "xvml:ST_Macro", stringValue },
        { "a:ST_Angle", int32Value },
        { "a:ST_DrawingElementId", uInt32Value },
        { "a:ST_PositiveFixedPercentage", int32Value },
        { "msink:ST_Point", stringValue },
        { "w:ST_DecimalNumber", int32Value },
        { "w:ST_HexColorRGB", hexBinaryValue },
        { "w:ST_HpsMeasure_O12", uInt32Value },
        { "w:ST_NonNegativeDecimalNumber", int32Value },
        { "w:ST_SignedDecimalNumberMax-1", int32Value },
        { "w:ST_SignedDecimalNumberMax-2", int32Value },
        { "w:ST_SignedHpsMeasure_O12", int32Value },
        { "w:ST_SignedTwipsMeasure_O12", int32Value },
        { "w:ST_StylePaneSortMethods_O12", hexBinaryValue },
        { "w:ST_TwipsMeasure_O12", uInt32Value },
        { "w:ST_UnsignedDecimalNumber", uInt32Value },
        { "w:ST_UnsignedDecimalNumberMin1", int32Value },
        { "xne:ST_Ref", stringValue },
        { "xfpb:CT_BagFeatureProperty", uInt32Value },
        { "xfpb:CT_IntFeatureProperty", int32Value },
        { "xfpb:CT_StringFeatureProperty", stringValue },
        { "xfpb:CT_BoolFeatureProperty", booleanValue },
        { "xfpb:CT_DecimalFeatureProperty", doubleValue },
        { "xfpb:CT_RelFeatureProperty", stringValue },
    };

    public static string GetSimpleType(this OpenXmlGeneratorServices context, QName qname, bool isList)
    {
        var type = context.GetSimpleTypeInternal(qname);

        return isList ? $"ListValue<{type}>" : type;
    }

    static string GetSimpleTypeInternal(this OpenXmlGeneratorServices services, QName qname)
    {
        if (mapping.TryGetValue(qname, out var mapped))
        {
            return mapped;
        }

        if (services.TryGetEnum(qname, out var @enum, out var ns))
        {
            return $"EnumValue<{ns}.{@enum.Name}>";
        }

        throw new InvalidOperationException($"Could not find simple type mapping for {qname}");
    }
}
