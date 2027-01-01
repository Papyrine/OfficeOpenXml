using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Makes small documents from XML, and appends one to another.
/// </summary>
/// <remarks>
/// From XML, because what appending has to cope with is mostly what the builder can't write.
/// </remarks>
static class AppendHelper
{
    const string namespaces =
        """
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
        xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
        mc:Ignorable="w14 w15"
        """;

    /// <summary>
    /// A root element with the content, and with the prefixes that the tests use.
    /// </summary>
    public static string Root(string name, string content) =>
        $"<{name} {namespaces}>{content}</{name}>";

    /// <param name="body">The content of the body.</param>
    /// <param name="styles">The content of the styles part, or null for none.</param>
    /// <param name="numbering">The content of the numbering part, or null for none.</param>
    /// <param name="settings">The content of the settings part, or null for none.</param>
    /// <param name="parts">Adds other parts, before the body is there.</param>
    public static byte[] Create(
        string body,
        string? styles = null,
        string? numbering = null,
        string? settings = null,
        Action<MainDocumentPart>? parts = null)
    {
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            if (styles != null)
            {
                main.AddNewPart<StyleDefinitionsPart>().Styles = new(Root("w:styles", styles));
            }

            if (numbering != null)
            {
                main.AddNewPart<NumberingDefinitionsPart>().Numbering = new(Root("w:numbering", numbering));
            }

            if (settings != null)
            {
                main.AddNewPart<DocumentSettingsPart>().Settings = new(Root("w:settings", settings));
            }

            parts?.Invoke(main);
            main.Document = new(Root("w:document", $"<w:body>{body}</w:body>"));
        }

        return stream.ToArray();
    }

    public static string Text(string text, string properties = "") =>
        $"<w:p>{(properties == "" ? "" : $"<w:pPr>{properties}</w:pPr>")}<w:r><w:t>{text}</w:t></w:r></w:p>";

    public static byte[] AppendToBytes(byte[] existing, byte[] source, WAppendOptions? options = null)
    {
        using var document = WDocument.OpenForAppend(existing);
        using (var view = WDocumentView.Open(source))
        {
            document.Append(view, options);
        }

        return DocumentAssert.IsValid(document);
    }

    /// <summary>
    /// The merged document, which was validated.
    /// </summary>
    public static MergedDocument Append(byte[] existing, byte[] source, WAppendOptions? options = null) =>
        new(AppendToBytes(existing, source, options));

    public static MergedDocument AppendToNew(byte[] source, WAppendOptions? options = null)
    {
        using var document = WDocument.Create();
        using var view = WDocumentView.Open(source);
        document.Append(view, options);
        return new(DocumentAssert.IsValid(document));
    }
}

/// <summary>
/// A document that others were appended to, for looking at its elements.
/// </summary>
sealed class MergedDocument(byte[] bytes) :
    IDisposable
{
    readonly WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(bytes), false);

    public byte[] Bytes => bytes;

    public MainDocumentPart Main => package.MainDocumentPart!;

    public W.Body Body => Main.Document!.Body!;

    public List<W.Paragraph> Paragraphs => [.. Body.Elements<W.Paragraph>()];

    public List<W.SectionProperties> Sections => [.. Body.Descendants<W.SectionProperties>()];

    public W.Settings Settings => Main.DocumentSettingsPart!.Settings!;

    public List<W.Style> Styles => [.. Main.StyleDefinitionsPart!.Styles!.Elements<W.Style>()];

    /// <summary>
    /// The paragraph that starts with this text.
    /// </summary>
    public W.Paragraph Paragraph(string text) =>
        Body.Descendants<W.Paragraph>().Single(_ => _.InnerText.StartsWith(text, StringComparison.Ordinal));

    public W.Style? Style(string? id) =>
        Styles.SingleOrDefault(_ => _.StyleId?.Value == id);

    public W.Style? StyleNamed(string name) =>
        Styles.SingleOrDefault(_ => _.StyleName?.Val?.Value == name);

    /// <summary>
    /// The style that a paragraph names.
    /// </summary>
    public W.Style? StyleOf(string text) =>
        Style(Paragraph(text).ParagraphProperties?.ParagraphStyleId?.Val?.Value);

    /// <summary>
    /// The text of the header or footer that a section refers to, or null when it doesn't.
    /// </summary>
    public string? Referenced<T>(W.SectionProperties section, W.HeaderFooterValues type)
        where T : W.HeaderFooterReferenceType
    {
        // Not as a T, because Rider then takes the null check for one that is never true
        var reference = section
            .Elements<T>()
            .SingleOrDefault<W.HeaderFooterReferenceType>(_ => (_.Type?.Value ?? W.HeaderFooterValues.Default) == type);
        if (reference == null)
        {
            return null;
        }

        return Main.GetPartById(reference.Id!.Value!).RootElement!.InnerText;
    }

    public string? Header(W.SectionProperties section) =>
        Referenced<W.HeaderReference>(section, W.HeaderFooterValues.Default);

    public void Dispose() =>
        package.Dispose();
}
