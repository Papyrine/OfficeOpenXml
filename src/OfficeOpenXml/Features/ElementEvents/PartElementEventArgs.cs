// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;
using OfficeOpenXml.Packaging;

readonly struct PartElementEventArgs(OpenXmlPart part, OpenXmlElement element, OpenXmlElement? parent)
{
    internal PartElementEventArgs(OpenXmlPart part, ElementEventArgs args)
        : this(part, args.Element, args.ParentElement)
    {
    }

    public OpenXmlPart Part { get; } = part;

    public OpenXmlElement Element { get; } = element;

    public OpenXmlElement? Parent { get; } = parent;
}
