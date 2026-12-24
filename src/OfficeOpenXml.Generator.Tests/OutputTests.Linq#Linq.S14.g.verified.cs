//HintName: Linq.S14.g.cs
// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml.Linq;

namespace DocumentFormat.OpenXml.Linq
{
    /// <summary>
    /// Declares XNamespace and XName fields for the xmlns:s14="urn:sample-org:extra" namespace.
    /// </summary>
    public static partial class S14
    {
        /// <summary>
        /// Defines the XML namespace associated with the s14 prefix.
        /// </summary>
        public static readonly XNamespace s14 = "urn:sample-org:extra";

        /// <summary>
        /// Represents the s14:effect XML element.
        /// </summary>
        /// <remarks>
        /// <para>As an XML element, it:</para>
        /// <list type="bullet">
        /// <item><description>has the following parent XML elements: <see cref="S.document" />.</description></item>
        /// <item><description>corresponds to the following strongly-typed classes: Effect.</description></item>
        /// </list>
        /// </remarks>
        public static readonly XName effect = s14 + "effect";
    }
}
