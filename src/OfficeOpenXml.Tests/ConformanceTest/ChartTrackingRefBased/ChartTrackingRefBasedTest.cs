// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using static OfficeOpenXml.Tests.TestAssets;

namespace OfficeOpenXml.Tests.ChartTrackingRefBased;

public class ChartTrackingRefBasedTest
{
    [Test]
    public async Task ChartTrackingRefBasedTest01()
    {
        using var stream = GetStream(Generated.ChartTrackingRefBased, true);

        var testEntities = new TestEntities(stream);

        testEntities.EditElements(stream);
        await testEntities.VerifyElements(stream);
    }

    [Test]
    public async Task ChartTrackingRefBasedTest03DeleteAddElement()
    {
        using var stream = GetStream(Generated.ChartTrackingRefBased, true);

        var testEntities = new TestEntities(stream);
        testEntities.DeleteElements(stream);
        await testEntities.VerifyDeleteElements(stream);

        testEntities.AddElements(stream);
        await testEntities.VerifyAddElements(stream);
    }
}
