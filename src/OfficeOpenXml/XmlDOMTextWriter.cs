// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml;

class XmlDOMTextWriter : XmlWriter
{
    readonly XmlWriter writer;

    public XmlDOMTextWriter(Stream stream) => writer = Create(stream);

    public XmlDOMTextWriter(Stream stream, XmlWriterSettings settings) => writer = Create(stream, settings);

    public XmlDOMTextWriter(TextWriter w)
    {
        var xwSettings = new XmlWriterSettings
        {
            Encoding = w.Encoding,
            OmitXmlDeclaration = true,
            ConformanceLevel = ConformanceLevel.Fragment,
        };

        writer = Create(w, xwSettings);
    }

    public override WriteState WriteState => writer.WriteState;

    public override void Flush() => writer.Flush();

    public override string? LookupPrefix(string ns) => writer.LookupPrefix(ns);

    public override void WriteBase64(byte[] buffer, int index, int count) => writer.WriteBase64(buffer, index, count);

    public override void WriteCData(string? text) => writer.WriteCData(text);

    public override void WriteCharEntity(char ch) => writer.WriteCharEntity(ch);

    public override void WriteChars(char[] buffer, int index, int count) => writer.WriteChars(buffer, index, count);

    public override void WriteComment(string? text) => writer.WriteComment(text);

    public override void WriteDocType(string name, string? pubid, string? sysid, string? subset) => writer.WriteDocType(name, pubid, sysid, subset);

    public override void WriteEndAttribute() => writer.WriteEndAttribute();

    public override void WriteEndDocument() => writer.WriteEndDocument();

    public override void WriteEndElement() => writer.WriteEndElement();

    public override void WriteEntityRef(string name) => writer.WriteEntityRef(name);

    public override void WriteFullEndElement() => writer.WriteFullEndElement();

    public override void WriteProcessingInstruction(string name, string? text) => writer.WriteProcessingInstruction(name, text);

    public override void WriteRaw(string data) => writer.WriteRaw(data);

    public override void WriteRaw(char[] buffer, int index, int count) => writer.WriteRaw(buffer, index, count);

    public override void WriteStartAttribute(string? prefix, string localName, string? ns)
    {
        if (string.IsNullOrEmpty(localName))
        {
            throw new ArgumentNullException(nameof(localName));
        }

        prefix ??= string.Empty;

        ns ??= string.Empty;

        if ((ns.Length == 0) && (prefix.Length != 0))
        {
            prefix = string.Empty;
        }

        writer.WriteStartAttribute(prefix, localName, ns);
    }

    public override void WriteStartDocument() => writer.WriteStartDocument();

    public override void WriteStartDocument(bool standalone) => writer.WriteStartDocument(standalone);

    public override void WriteStartElement(string? prefix, string localName, string? ns)
    {
        if (string.IsNullOrEmpty(localName))
        {
            throw new ArgumentNullException(nameof(localName));
        }

        prefix ??= string.Empty;

        ns ??= string.Empty;

        if ((ns.Length == 0) && (prefix.Length != 0))
        {
            prefix = string.Empty;
        }

        writer.WriteStartElement(prefix, localName, ns);
    }

    public override void WriteString(string? text)
    {
        if (!string.IsNullOrEmpty(text))
        {
            writer.WriteString(text);
        }
    }

    public override void WriteSurrogateCharEntity(char lowChar, char highChar) => writer.WriteSurrogateCharEntity(lowChar, highChar);

    public override void WriteWhitespace(string? ws) => writer.WriteWhitespace(ws);

    public override XmlWriterSettings? Settings => writer.Settings;

    public override string? XmlLang => writer.XmlLang;

    public override XmlSpace XmlSpace => writer.XmlSpace;

    public override void Close() => writer.Close();

    protected override void Dispose(bool disposing)
    {
        base.Dispose(disposing);

        if (disposing)
        {
            writer.Dispose();
        }
    }
}
