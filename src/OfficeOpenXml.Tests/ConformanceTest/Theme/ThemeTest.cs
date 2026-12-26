// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using static OfficeOpenXml.Tests.TestAssets;

namespace OfficeOpenXml.Tests.Theme;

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

        TestEntities.EditAttribute(stream);
        await TestEntities.VerifyAttribute(stream);
    }

    [Test]
    public async Task Theme03DeleteAttribute()
    {
        using var stream = GetStream(Generated.Theme, true);

        TestEntities.DeletAttribute(stream);
        await TestEntities.VerifyDeletedAttribute(stream);

        TestEntities.AddAttribute(stream);
        await TestEntities.VerifyAddedAttribute(stream);
    }
}
