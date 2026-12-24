// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Wordprocessing;

public partial class TableJustification
{
    const string strictTranslationLocalName = "val";

    static readonly Dictionary<string, string> attributeMap = new(StringComparer.Ordinal)
    {
        { "start", "left" },
        { "end", "right" },
    };

    /// <remarks>
    /// See §14.11.3 of ISO/IEC 29500-4 for details on this translation
    /// </remarks>
    private protected override bool StrictTranslateAttribute(in OpenXmlQualifiedName qname, string? value)
    {
        if (string.Equals(strictTranslationLocalName, qname.Name, StringComparison.Ordinal) && value is not null && attributeMap.TryGetValue(value, out var result))
        {
            value = result;
        }

        return base.StrictTranslateAttribute(qname, value);
    }
}
