// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using static OfficeOpenXml.Tests.TestAssets;

namespace OfficeOpenXml.Tests.Slicer;

public class SlicerTest
{
    [Test]
    public async Task Slicer01EditElement()
    {
        using var stream = GetStream(Generated.Slicer, true);

        var testEntities = new TestEntities();
        testEntities.EditElements(stream);
        await testEntities.VerifyElements(stream);
    }
}
