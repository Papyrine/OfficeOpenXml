// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Packaging;

/// <summary>
/// A collection of extensions for <see cref="SpreadsheetDocument"/>
/// </summary>
public static class SpreadsheetDocumentExtensions
{
    /// <summary>
    /// Sets up the <paramref name="spreadsheet"/> to ignore any <see cref="CalculationChainPart"/> relationships if the part is not there.
    /// </summary>
    public static void IgnoreCalculationChainPartRelationship(this SpreadsheetDocument spreadsheet)
    {
        ArgumentNullException.ThrowIfNull(spreadsheet);

        spreadsheet.IgnoreRelationship(CalculationChainPart.RelationshipTypeConstant);
    }
}
