// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Text;
using System.Xml;
using static System.FormattableString;

namespace OfficeOpenXml
{
    /// <summary>
    /// Represents an Open XML non element node (i.e. PT, Comments, Entity, Notation, XmlDeclaration).
    /// </summary>
    public class OpenXmlMiscNode : OpenXmlElement
    {
        const string StrCDataSectionName = "#cdata-section";
        const string StrCommentName = "#comment";
        const string StrTextName = "#text";
        const string StrNonSignificantWhitespaceName = "#whitespace";
        const string StrSignificantWhitespaceName = "#significant-whitespace";
        const string StrXmlDeclaration = "xml-declaration";

        static readonly char[] _charactersToEscape = ['&', '<', '>', '\r'];

        /// <summary>
        /// Initializes a new instance of the OpenXmlMiscNode class using the
        /// supplied XmlNodeType value.
        /// </summary>
        /// <param name="nodeType">
        /// The XmlNodeType value.
        /// </param>
        public OpenXmlMiscNode(XmlNodeType nodeType)
            : base()
        {
            switch (nodeType)
            {
                case XmlNodeType.Element:
                case XmlNodeType.Attribute:

                case XmlNodeType.Document:
                case XmlNodeType.DocumentFragment:
                case XmlNodeType.DocumentType: // not allowed when DtdProcessing = DtdProcessing.Prohibit
                case XmlNodeType.EndElement:
                case XmlNodeType.EndEntity:
                case XmlNodeType.Entity: // not allowed when DtdProcessing = DtdProcessing.Prohibit
                case XmlNodeType.EntityReference:
                case XmlNodeType.Notation: // not allowed when DtdProcessing = DtdProcessing.Prohibit
                case XmlNodeType.None:
                    throw new ArgumentOutOfRangeException(nameof(nodeType));
            }

            XmlNodeType = nodeType;
        }

        /// <summary>
        /// Initializes a new instance of the OpenXmlMiscNode class using the
        /// supplied XmlNodeType and outer XML values.
        /// </summary>
        /// <param name="nodeType">The XmlNodeType value.</param>
        /// <param name="outerXml">The outer XML of the element.</param>
        public OpenXmlMiscNode(XmlNodeType nodeType, string outerXml)
            : this(nodeType)
        {
            if (string.IsNullOrEmpty(outerXml))
            {
                throw new ArgumentNullException(nameof(outerXml));
            }

            // check the out XML match the nodeType
            using (var stringReader = new StringReader(outerXml))
            {
                var settings = new XmlReaderSettings
                {
                    DtdProcessing = DtdProcessing.Prohibit, // set to prohibit explicitly for security fix
                };

                using (var xmlReader = XmlConvertingReaderFactory.Create(stringReader, Features.GetNamespaceResolver(), settings))
                {
                    xmlReader.Read();

                    if (xmlReader.NodeType != nodeType)
                    {
                        throw new ArgumentException(ExceptionMessages.InvalidOuterXmlForMiscNode);
                    }
                }
            }

            RawOuterXml = outerXml;
        }

        /// <summary>
        /// Gets the type of XML node.
        /// </summary>
        public XmlNodeType XmlNodeType { get; private set; }

        /// <inheritdoc/>
        public override bool HasChildren => false;

        /// <inheritdoc/>
        public override string LocalName
        {
            get
            {
                var localName = string.Empty;
                switch (XmlNodeType)
                {
                    case XmlNodeType.CDATA:
                        localName = StrCDataSectionName;
                        break;

                    case XmlNodeType.Comment:
                        localName = StrCommentName;
                        break;

                    case XmlNodeType.ProcessingInstruction:
                        using (var stringReader = new StringReader(OuterXml))
                        {
                            var settings = new XmlReaderSettings
                            {
                                DtdProcessing = DtdProcessing.Prohibit,
                            };

                            using (var xmlReader = XmlConvertingReaderFactory.Create(stringReader, Features.GetNamespaceResolver(), settings))
                            {
                                xmlReader.Read();
                                localName = xmlReader.LocalName;
                            }
                        }

                        break;

                    case XmlNodeType.Text:
                        localName = StrTextName;
                        break;

                    case XmlNodeType.Whitespace:
                        localName = StrNonSignificantWhitespaceName;
                        break;

                    case XmlNodeType.SignificantWhitespace:
                        localName = StrSignificantWhitespaceName;
                        break;

                    case XmlNodeType.XmlDeclaration:
                        localName = StrXmlDeclaration;
                        break;

                    case XmlNodeType.Element:
                    case XmlNodeType.Attribute:

                    case XmlNodeType.Document:
                    case XmlNodeType.DocumentFragment:
                    case XmlNodeType.DocumentType: // not allowed when DtdProcessing = DtdProcessing.Prohibit
                    case XmlNodeType.EndElement:
                    case XmlNodeType.EndEntity:
                    case XmlNodeType.Entity: // not allowed when DtdProcessing = DtdProcessing.Prohibit
                    case XmlNodeType.EntityReference:
                    case XmlNodeType.Notation: // not allowed when DtdProcessing = DtdProcessing.Prohibit
                    case XmlNodeType.None:
                        Debug.Assert(false);
                        break;
                }

                return localName;
            }
        }

        /// <inheritdoc/>
        public override string NamespaceUri => string.Empty;

        /// <inheritdoc/>
        public override string Prefix => string.Empty;

        /// <inheritdoc/>
        public override XmlQualifiedName XmlQualifiedName => throw new InvalidOperationException();

        /// <inheritdoc/>
        public override string InnerXml
        {
            get => string.Empty;

            set => throw new InvalidOperationException(ExceptionMessages.InnerXmlCannotBeSet);
        }

        /// <inheritdoc/>
        public override OpenXmlElement CloneNode(bool deep) => new OpenXmlMiscNode(XmlNodeType)
        {
            OuterXml = OuterXml,
        };

        /// <inheritdoc/>
        public override void RemoveAllChildren()
        {
        }

        /// <inheritdoc/>
        internal override void WriteContentTo(XmlWriter w) => throw new NotImplementedException(ExceptionMessages.NonImplemented);

        /// <inheritdoc/>
        public override void WriteTo(XmlWriter xmlWriter)
        {
            ArgumentNullException.ThrowIfNull(xmlWriter);

            // write out the raw xml
            xmlWriter.WriteRaw(RawOuterXml);
        }

        /// <inheritdoc/>
        private protected override void LazyLoad(XmlReader xmlReader) => Populate(xmlReader, OpenXmlLoadMode.Full);

        /// <inheritdoc/>
        private protected override void ParseXml()
        {
        }

        /// <summary>
        /// Load the out xml from the XmlReader.
        /// </summary>
        /// <param name="xmlReader"></param>
        /// <remarks>The XmlReader not be moved.</remarks>
        internal void LoadOuterXml(System.Xml.XmlReader xmlReader)
        {
            LoadedValue = xmlReader.Value;

            switch (xmlReader.NodeType)
            {
                case XmlNodeType.None:
                    break;

                case XmlNodeType.XmlDeclaration:
                    break;

                case XmlNodeType.Element:
                    break;

                case XmlNodeType.EndElement:
                    break;

                case XmlNodeType.Notation:
                    break;

                case XmlNodeType.Attribute:
                    break;

                case XmlNodeType.Text:
                    RawOuterXml = Escape(xmlReader.Value);
                    break;

                case XmlNodeType.CDATA:
                    RawOuterXml = Invariant($"<![CDATA[{xmlReader.Value}]]>");
                    break;

                case XmlNodeType.SignificantWhitespace:
                    RawOuterXml = Escape(xmlReader.Value);
                    break;

                case XmlNodeType.Whitespace:
                    break; // O15:#3024890, OpenXmlMiscNode ignores the Whitespace NodeType.

                case XmlNodeType.ProcessingInstruction:
                    RawOuterXml = Invariant($"<?{xmlReader.Name} {xmlReader.Value}?>");
                    break;

                case XmlNodeType.Comment:
                    RawOuterXml = Invariant($"<!--{xmlReader.Value}-->");
                    break;

                case XmlNodeType.Document:
                    break;

                case XmlNodeType.DocumentType:
                    break;

                case XmlNodeType.EntityReference:
                    RawOuterXml = xmlReader.Name;
                    break;

                case XmlNodeType.Entity:
                    break;

                case XmlNodeType.DocumentFragment:
                case XmlNodeType.EndEntity:
                default:
                    break;
            }
        }

        /// <inheritdoc/>
        internal override void LoadAttributes(XmlReader xmlReader)
        {
        }

        /// <inheritdoc/>
        private protected override void Populate(XmlReader xmlReader, OpenXmlLoadMode loadMode)
        {
            LoadOuterXml(xmlReader);
            xmlReader.Read();
        }

        /// <summary>
        /// Gets the text that was loaded, where <see cref="OpenXmlElement.OuterXml"/> has its markup.
        /// </summary>
        internal string LoadedValue { get; private set; } = string.Empty;

        // A carriage return would be read back as a line feed
        static string Escape(string text) =>
            text.IndexOfAny(_charactersToEscape) < 0
                ? text
                : new StringBuilder(text)
                    .Replace("&", "&amp;")
                    .Replace("<", "&lt;")
                    .Replace(">", "&gt;")
                    .Replace("\r", "&#xD;")
                    .ToString();

        internal static OpenXmlMiscNode CreateFromText(string text)
            => new OpenXmlMiscNode(XmlNodeType.Text)
            {
                RawOuterXml = Escape(text),
            };

        internal static OpenXmlMiscNode CreateFromCdata(string value)
            => new OpenXmlMiscNode(XmlNodeType.CDATA)
            {
                RawOuterXml = Invariant($"<![CDATA[{value}]]>"),
            };

        internal static OpenXmlMiscNode CreateFromSignificantWhitespace(string whitespace)
            => new OpenXmlMiscNode(XmlNodeType.SignificantWhitespace)
            {
                RawOuterXml = Escape(whitespace),
            };
    }
}
