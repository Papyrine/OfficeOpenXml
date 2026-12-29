// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

public static class TestPackageExtensions
{
    /// <summary>
    /// Get Main Part of current package
    /// </summary>
    /// <param name="package">current package</param>
    /// <returns>Return main part of current package.</returns>
    public static OpenXmlPart MainPart(this OpenXmlPackage package)
    {
        OpenXmlPart? part = package switch
        {
            WordprocessingDocument word => word.MainDocumentPart,
            SpreadsheetDocument spreadsheet => spreadsheet.WorkbookPart,
            PresentationDocument presentation => presentation.PresentationPart,
            _ => null
        };

        return part ?? throw new ArgumentException($"The {package.GetType().Name} has no main part.", nameof(package));
    }

    /// <summary>
    /// Get Non-Main Part of current package
    /// </summary>
    /// <param name="package">current package</param>
    /// <returns>Return non-main part of current package, null if not exist.</returns>
    public static IEnumerable<OpenXmlPart> NonMainParts(this OpenXmlPackage package) => package.DescendantParts()
            .Where(_ => _.IsReflectable() && !_.IsMainPart());
}
