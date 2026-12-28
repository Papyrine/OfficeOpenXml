// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

public class SlicerTest
{
    [Test]
    public async Task Slicer01EditElement()
    {
        using var stream = GetStream(Generated.Slicer, true);

        SlicerTestEntities.EditElements(stream);
        await SlicerTestEntities.VerifyElements(stream);
    }
}
