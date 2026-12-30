// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml;

/// <summary>
/// A collection of options for reading part information.
/// </summary>
[SuppressMessage("Performance", "CA1815:Override equals and operator equals on value types", Justification = "This type should not be used for equality")]
public struct OpenXmlPartReaderOptions
{
    /// <summary>
    /// Gets or sets a value indicating  whether miscellaneous nodes are read.
    /// </summary>
    public bool ReadMiscellaneousNodes { get; set; }

    /// <summary>
    /// Gets or sets the maximum characters allowed in a part.
    /// </summary>
    public long MaxCharactersInPart { get; set; }

    /// <summary>
    /// Gets or sets how deep the elements of a part can be nested, where the root element is 1. Zero (0) means the limit of the package, or none for a stream.
    /// </summary>
    public int MaxDepthInPart { get; set; }

    /// <summary>
    /// Gets or sets a value indicating whether whitespace will be ignored.
    /// </summary>
    public bool IgnoreWhitespace { get; set; }

    /// <summary>
    /// Gets or sets a value indicating whether the stream should be closed on the part reader being closed.
    /// </summary>
    public bool CloseStream { get; set; }

    internal OpenXmlPartReaderOptions UpdateForPart(OpenXmlPart part) => new()
    {
        ReadMiscellaneousNodes = ReadMiscellaneousNodes,
        MaxCharactersInPart = MaxCharactersInPart != 0 ? MaxCharactersInPart : part.MaxCharactersInPart,
        MaxDepthInPart = MaxDepthInPart != 0 ? MaxDepthInPart : part.MaxDepthInPart,
        IgnoreWhitespace = IgnoreWhitespace,
        CloseStream = true,
    };
}
