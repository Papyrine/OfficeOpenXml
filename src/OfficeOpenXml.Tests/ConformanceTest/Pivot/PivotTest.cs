// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

public class PivotTest
{
    [Test]
    public async Task PivotConnection01EditElement()
    {
        using var stream = GetStream(Generated.Pivot, true);

        var entities = new ConnectionTestEntities(stream);

        entities.EditElement(stream);
        await entities.VerifyElement(stream);
    }

    [Test]
    public async Task PivotConnection03DeleteElement()
    {
        using var stream = GetStream(Generated.Pivot, true);

        _ = new ConnectionTestEntities(stream);

        ConnectionTestEntities.DeleteElement(stream);
        await ConnectionTestEntities.VerifyDeletedElement(stream);
    }

    [Test]
    public async Task PivotConnection03AddElement()
    {
        using var stream = GetStream(Generated.Pivot, true);

        var entities = new ConnectionTestEntities(stream);

        entities.AddElement(stream);
        await entities.VerifyAddedElement(stream);
    }
}
