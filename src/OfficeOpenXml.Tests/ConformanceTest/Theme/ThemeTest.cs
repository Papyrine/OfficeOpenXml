// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

public class ThemeTest
{
    [Test]
    public async Task Theme01EditAttribute()
    {
        using var stream = GetStream(Generated.Theme, true);

        // Adding ThemeId
        using (var doc = PresentationDocument.Open(stream, true))
        {
            doc.PresentationPart!.SlideMasterParts.First().ThemePart!.Theme!.ThemeId = new("TEST");
        }

        ThemeTestEntities.EditAttribute(stream);
        await ThemeTestEntities.VerifyAttribute(stream);
    }

    [Test]
    public async Task Theme03DeleteAttribute()
    {
        using var stream = GetStream(Generated.Theme, true);

        ThemeTestEntities.DeletAttribute(stream);
        await ThemeTestEntities.VerifyDeletedAttribute(stream);

        ThemeTestEntities.AddAttribute(stream);
        await ThemeTestEntities.VerifyAddedAttribute(stream);
    }
}
