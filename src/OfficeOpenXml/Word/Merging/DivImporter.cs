using OfficeOpenXml.Word;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Copies the blocks of a web page that paragraphs and rows say they are in.
/// </summary>
/// <remarks>
/// When Word opens a web page, it remembers the margins and borders of each block in the web
/// settings, and the content only has the id of the block. Word still shows them once it is a
/// document.
/// </remarks>
sealed class DivImporter(Document target, MainDocumentPart source)
{
    readonly Dictionary<string, string> mapped = new(StringComparer.Ordinal);
    HashSet<string>? used;
    int next;

    /// <summary>
    /// The id in the target for one of the source. Null for a block that isn't defined.
    /// </summary>
    internal string? Map(string? id)
    {
        if (id == null)
        {
            return null;
        }

        if (!mapped.ContainsKey(id) &&
            Find(id) is { } div)
        {
            // What is around it has margins too.
            Add(div.Ancestors<W.Div>().LastOrDefault() ?? div);
        }

        return mapped.TryGetValue(id, out var result) ? result : null;
    }

    W.Div? Find(string id) =>
        source.WebSettingsPart?
            .WebSettings?
            .Descendants<W.Div>()
            .FirstOrDefault(_ => _.Id?.Value == id);

    void Add(W.Div div)
    {
        var part = target.MainPart.WebSettingsPart ??
                   target.MainPart.AddNewPart<WebSettingsPart>();
        var settings = part.WebSettings ??= new();
        used ??= UsedIds(settings);

        var copy = (W.Div) div.CloneNode(true);
        foreach (var block in copy.Descendants<W.Div>().Prepend(copy))
        {
            if (block.Id?.Value is not { } id)
            {
                continue;
            }

            var unique = id;
            while (!used.Add(unique))
            {
                next++;
                unique = next.ToString(CultureInfo.InvariantCulture);
            }

            mapped[id] = unique;
            block.Id = unique;
        }

        var divs = settings.Divs ??= new();
        divs.AppendChild(copy);
    }

    // The ones that content refers to count as well, because it can do that without a block for it.
    HashSet<string> UsedIds(W.WebSettings settings) =>
        new(
            settings
                .Descendants<W.Div>()
                .Select(_ => _.Id?.Value)
                .Concat(
                    target
                        .Stories
                        .SelectMany(_ => _.Descendants<W.DivId>())
                        .Select(_ => _.Val?.Value))
                .OfType<string>(),
            StringComparer.Ordinal);
}
