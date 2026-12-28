// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

public class ThreadingInfoTest
{
    [Test]
    public async Task ThreadingInfo01EditElement()
    {
        using var stream = GetStream(Generated.ChartTrackingRefBased, true);

        var testEntities = new ThreadingInfoTestEntities(stream);
        testEntities.EditElements(stream);
        await testEntities.VerifyElements(stream);
    }

    [Test]
    public async Task ThreadingInfo03DeleteAddElement()
    {
        using var stream = GetStream(Generated.ChartTrackingRefBased, true);

        var testEntities = new ThreadingInfoTestEntities(stream);
        testEntities.DeleteElements(stream);
        await testEntities.VerifyDeleteElements(stream);

        testEntities.AddElements(stream);
        await testEntities.VerifyAddElements(stream);
    }
}
