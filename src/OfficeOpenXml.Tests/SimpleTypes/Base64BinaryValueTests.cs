// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.SimpleTypes;

[InheritsTests]
public class Base64BinaryValueTests : OpenXmlComparableSimpleReferenceTests<string>
{
    static readonly string smallString = Convert.ToBase64String([31, 32, 33, 34, 35, 36]);
    static readonly string largeString = Convert.ToBase64String([41, 42, 43, 44, 45, 46]);

    public Base64BinaryValueTests()
    {
        SmallValue1 = new Base64BinaryValue(smallString);
        SmallValue2 = new Base64BinaryValue(smallString);

        NullValue1 = new Base64BinaryValue();
        NullValue2 = new Base64BinaryValue();

        LargeValue = new Base64BinaryValue(largeString);

        Console.WriteLine(smallString);
        Console.WriteLine(largeString);
    }
}
