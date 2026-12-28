// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

public class WorkBookPrTest
{
    [Test]
    public async Task WorkBookPr01EditElement()
    {
        using var stream = GetStream(Generated.WorkbookPr, true);

        _ = new WorkBookPrTestEntities(stream);

        await WorkBookPrTestEntities.EditElements(stream);
        await WorkBookPrTestEntities.VerifyElements(stream);
    }

    [Test]
    public async Task WorkBookPr03DeleteElement()
    {
        using var stream = GetStream(Generated.WorkbookPr, true);

        var testEntities = new WorkBookPrTestEntities(stream);

        testEntities.DeleteElements(stream);
        await testEntities.VerifyDeleteElements(stream);

        testEntities.AddElement(stream);
        await WorkBookPrTestEntities.VerifyAddElements(stream);
    }
}
