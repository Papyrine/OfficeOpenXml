// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.Theme;

public class TestEntities
{
    // Theme ID values
    const string themeId1 = "{BBB17459-96FE-44C7-A45E-966A49711E99}";
    const string themeId2 = "{E13D3DE1-D0A1-4459-9464-6F999792E799}";

    /// <summary>
    /// Editing theme id attribute
    /// </summary>
    /// <param name="stream">Target Excel stream</param>
    /// <param name="log">Logger</param>
    internal static void EditAttribute(Stream stream)
    {
        using var package = PresentationDocument.Open(stream, true);
        package.PresentationPart!.SlideMasterParts.First().ThemePart!.Theme!.ThemeId!.Value = themeId2;
    }

    /// <summary>
    /// Verifying the theme id attribute the existence
    /// </summary>
    /// <param name="stream">Target Excel stream</param>
    /// <param name="log">Logger</param>
    internal static async Task VerifyAttribute(Stream stream)
    {
        using var package = PresentationDocument.Open(stream, false);
        await Assert.That(package.PresentationPart!.SlideMasterParts.First().ThemePart!.Theme!.ThemeId!.Value).IsEqualTo(themeId2);
    }

    /// <summary>
    /// Deleting theme id attribute
    /// </summary>
    /// <param name="stream">Target Excel stream</param>
    /// <param name="log">Logger</param>
    internal static void DeletAttribute(Stream stream)
    {
        using var package = PresentationDocument.Open(stream, true);
        package.PresentationPart!.SlideMasterParts.First().ThemePart!.Theme!.ThemeId = null;
    }

    /// <summary>
    /// Verifying the theme id attribute of deleting
    /// </summary>
    /// <param name="stream">Target Excel stream</param>
    /// <param name="log">Logger</param>
    internal static async Task VerifyDeletedAttribute(Stream stream)
    {
        using var package = PresentationDocument.Open(stream, false);
        await Assert.That(package.PresentationPart!.SlideMasterParts.First().ThemePart!.Theme!.ThemeId is null).IsTrue().Because($"Theme id attribute is not deleted. ID value=[{package.PresentationPart.SlideMasterParts.First().ThemePart!.Theme!.ThemeId}]");
    }

    /// <summary>
    /// Append the theme id attribute
    /// </summary>
    /// <param name="stream">Target excel stream</param>
    /// <param name="log">Logger</param>
    internal static void AddAttribute(Stream stream)
    {
        using var package = PresentationDocument.Open(stream, true);
        package.PresentationPart!.SlideMasterParts.First().ThemePart!.Theme!.ThemeId = themeId1;
    }

    /// <summary>
    /// Verifying the theme id attribute the appending
    /// </summary>
    /// <param name="stream">Target Excel stream</param>
    /// <param name="log">Logger</param>
    internal static async Task VerifyAddedAttribute(Stream stream)
    {
        using var package = PresentationDocument.Open(stream, false);
        await Assert.That(package.PresentationPart!.SlideMasterParts.First().ThemePart!.Theme!.ThemeId!.Value).IsEqualTo(themeId1);
    }
}
