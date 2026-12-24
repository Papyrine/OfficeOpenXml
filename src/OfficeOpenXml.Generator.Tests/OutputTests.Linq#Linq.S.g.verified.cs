//HintName: Linq.S.g.cs
// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml.Linq;

namespace DocumentFormat.OpenXml.Linq
{
    /// <summary>
    /// Declares XNamespace and XName fields for the xmlns:s="http://sample.org/main" namespace.
    /// </summary>
    public static partial class S
    {
        /// <summary>
        /// Defines the XML namespace associated with the s prefix.
        /// </summary>
        public static readonly XNamespace s = "http://sample.org/main";

        /// <summary>
        /// Represents the s:document XML element.
        /// </summary>
        /// <remarks>
        /// <para>As an XML element, it:</para>
        /// <list type="bullet">
        /// <item><description>has the following child XML elements: <see cref="text" />, <see cref="S14.effect" />.</description></item>
        /// <item><description>has the following XML attributes: <see cref="NoNamespace.align" />, <see cref="version" />.</description></item>
        /// <item><description>corresponds to the following strongly-typed classes: Document.</description></item>
        /// </list>
        /// </remarks>
        public static readonly XName document = s + "document";

        /// <summary>
        /// Represents the s:settings XML element.
        /// </summary>
        /// <remarks>
        /// <para>As an XML element, it:</para>
        /// <list type="bullet">
        /// <item><description>corresponds to the following strongly-typed classes: Settings.</description></item>
        /// </list>
        /// </remarks>
        public static readonly XName settings = s + "settings";

        /// <summary>
        /// Represents the s:slide XML element.
        /// </summary>
        /// <remarks>
        /// <para>As an XML element, it:</para>
        /// <list type="bullet">
        /// <item><description>corresponds to the following strongly-typed classes: Slide.</description></item>
        /// </list>
        /// </remarks>
        public static readonly XName slide = s + "slide";

        /// <summary>
        /// Represents the s:text XML element.
        /// </summary>
        /// <remarks>
        /// <para>As an XML element, it:</para>
        /// <list type="bullet">
        /// <item><description>has the following parent XML elements: <see cref="document" />.</description></item>
        /// <item><description>corresponds to the following strongly-typed classes: Text.</description></item>
        /// </list>
        /// </remarks>
        public static readonly XName text = s + "text";

        /// <summary>
        /// Represents the s:version XML attribute.
        /// </summary>
        /// <remarks>
        /// <para>As an XML attribute, it:</para>
        /// <list type="bullet">
        /// <item><description>is contained in the following XML elements: <see cref="document" />.</description></item>
        /// <item><description>corresponds to the following strongly-typed properties: Document.Version.</description></item>
        /// </list>
        /// </remarks>
        public static readonly XName version = s + "version";
    }
}
