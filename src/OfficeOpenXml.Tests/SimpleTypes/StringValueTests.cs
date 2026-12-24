// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.SimpleTypes;

[InheritsTests]
public class StringValueTests : OpenXmlComparableSimpleReferenceTests<string>
{
    const string smallString = "abcdef";
    const string largeString = "uvwxyz";

    public StringValueTests()
    {
        SmallValue1 = new StringValue(smallString);
        SmallValue2 = new StringValue(smallString);

        NullValue1 = new StringValue();
        NullValue2 = new StringValue();

        LargeValue = new StringValue(largeString);
    }
}
