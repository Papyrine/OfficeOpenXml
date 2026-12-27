// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml.Linq;

namespace OfficeOpenXml.Linq;

public static partial class P188
{
    /// <summary>
    /// Represents the p188:ext XML element.
    /// </summary>
    /// <remarks>
    /// <para>As an XML element, it:</para>
    /// <list type="bullet">
    /// <item><description>has the following parent XML elements: <see cref="extLst" />.</description></item>
    /// <item><description>has the following child XML elements: <see cref="P223.reactions" />, <see cref="P228.taskDetails" />.</description></item>
    /// <item><description>corresponds to the following strongly-typed classes: CommentPropertiesExtension.</description></item>
    /// </list>
    /// </remarks>
    [Obsolete("Unused property, prefer OfficeOpenXml.Linq.P.ext", true)]
    [System.ComponentModel.EditorBrowsable(System.ComponentModel.EditorBrowsableState.Never)]
    // Not from the p188 field: it is in a generated file, which is compiled after this one, so it would still be null here
    public static readonly XName ext = XName.Get("ext", "http://schemas.microsoft.com/office/powerpoint/2018/8/main");
}
