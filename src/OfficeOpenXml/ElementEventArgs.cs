// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml;

/// <summary>
/// Represents arguments for element events.
/// </summary>
/// <param name="element">The element that caused the event.</param>
/// <param name="parentElement">The parent element of the element that caused the event.</param>
public class ElementEventArgs(OpenXmlElement element, OpenXmlElement parentElement) : EventArgs
{
    /// <summary>
    /// Gets the element that caused the event.
    /// </summary>
    public OpenXmlElement Element { get; } = element;

    /// <summary>
    /// Gets the parent element of the element that caused the event.
    /// </summary>
    public OpenXmlElement ParentElement { get; } = parentElement;
}
