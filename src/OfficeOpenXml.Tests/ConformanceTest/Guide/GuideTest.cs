// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

public class GuideTest
{
    [Test]
    public async Task Guide01EditElement()
    {
        using var stream = GetStream(Generated.Guide, true);
        var testEntities = new GuideTestEntities(stream);

        testEntities.EditElement(stream);
        await testEntities.VerifyElement(stream);
    }

    [Test]
    public async Task Guide03DeleteAddElement()
    {
        using var stream = GetStream(Generated.Guide, true);
        var testEntities = new GuideTestEntities(stream);

        GuideTestEntities.DeleteElement(stream);
        await GuideTestEntities.VerifyDeletedElement(stream);

        testEntities.AddElement(stream);
        await testEntities.VerifyAddedElemenet(stream);
    }
}
