// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Generator.Schematron;

/// <summary>
/// AttrValueSetWhenOther
/// 1.1 attribute cannot omit
/// element;attribute
/// OfficeOpenXml.Wordprocessing.Comment;w:id
/// </summary>
record Schematron1_1(ElementReference Type, AttributeReference Attribute) : ISchematron
{
    // attribute cannot omit
    // element;attribute
    // @attribute
    public static IEnumerable<ISchematron> Parse(SchematronEntry data, SyntaxTree tree)
    {
        var contextElements = ParseContext.ParseContextElement(data.Context);
        foreach (var type in contextElements)
        {
            var attribute = ParseContext.ParseAttribute(data.Test.TrimStart('@'));

            yield return new Schematron1_1(type, attribute);
        }
    }
}
