namespace OfficeOpenXml.Word;

/// <summary>
/// How <see cref="Document.Append"/> adds a document to the end of another.
/// </summary>
public sealed class AppendOptions
{
    /// <summary>
    /// Where the appended document begins. The default is the next page.
    /// </summary>
    /// <remarks>
    /// The appended document keeps its own page size and margins whichever is used.
    /// <see cref="SectionStart.Continuous"/> only carries on down the same page when both have the
    /// same page size, because a page can't have two.
    /// </remarks>
    public SectionStart Start { get; set; } = SectionStart.NewPage;

    /// <summary>
    /// Whether the appended document keeps its look, which is the default, or takes on the look of
    /// the existing one.
    /// </summary>
    public AppendStyles Styles { get; set; } = AppendStyles.KeepLook;

    /// <summary>
    /// Whether the page numbers of the appended document start at 1. By default, they continue from
    /// the existing document, unless the appended one states the number that it starts at.
    /// </summary>
    public bool RestartPageNumbers { get; set; }
}
