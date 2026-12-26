// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;
using OfficeOpenXml.Features;

/// <summary>
/// What most elements don't have. It is kept out of <see cref="OpenXmlElement"/>, so that each element only has one
/// reference to it. A large document has millions of elements.
/// </summary>
sealed class RareElementState
{
    internal IFeatureCollection? Features { get; set; }

    internal string? RawOuterXml { get; set; }

    internal List<OpenXmlAttribute>? ExtendedAttributesField { get; set; }

    internal MarkupCompatibilityAttributes? McAttributes { get; set; }

    internal List<KeyValuePair<string, string>>? NsMappings { get; set; }

    internal OpenXmlElement[]? ChildIndex { get; set; }
}
