using OfficeOpenXml.Word;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Adds what the font table of a document says about fonts that the one it is appended to doesn't
/// know, and the fonts that are embedded in it.
/// </summary>
/// <remarks>
/// The table is how Word finds a substitute for a font that isn't installed.
/// </remarks>
static class FontImporter
{
    internal static void Import(MainDocumentPart source, Document target, PartCopier parts)
    {
        if (source.FontTablePart is not { Fonts: { } fonts } sourcePart)
        {
            return;
        }

        var part = target.MainPart.FontTablePart ??
                   target.MainPart.AddNewPart<FontTablePart>();
        var root = part.Fonts ??= new();
        NamespaceImporter.Merge(fonts, root, []);

        var existing = new Dictionary<string, W.Font>(StringComparer.OrdinalIgnoreCase);
        foreach (var font in root.Elements<W.Font>())
        {
            if (font.Name?.Value is { } name)
            {
                existing[name] = font;
            }
        }

        var embedded = false;
        foreach (var font in fonts.Elements<W.Font>())
        {
            if (font.Name?.Value is not { } name)
            {
                continue;
            }

            if (!existing.TryGetValue(name, out var known))
            {
                known = (W.Font) font.CloneNode(true);
                foreach (var file in known.Elements<W.FontRelationshipType>())
                {
                    parts.Apply(file, sourcePart, part);
                    embedded = true;
                }

                root.AppendChild(known);
                existing[name] = known;
                continue;
            }

            if (known.Elements<W.FontRelationshipType>().Any())
            {
                continue;
            }

            foreach (var file in font.Elements<W.FontRelationshipType>().ToList())
            {
                var copy = file.CloneNode(true);
                parts.Apply(copy, sourcePart, part);
                SchemaOrder.Add(known, copy);
                embedded = true;
            }
        }

        if (embedded)
        {
            KeepEmbedding(source, target);
        }
    }

    // Without these, Word drops the embedded fonts when it saves the document.
    static void KeepEmbedding(MainDocumentPart source, Document target)
    {
        var from = source.DocumentSettingsPart?.Settings;
        var to = target.RequireSettings();
        foreach (var setting in new OpenXmlElement?[]
                 {
                     from?.GetFirstChild<W.EmbedTrueTypeFonts>(),
                     from?.GetFirstChild<W.SaveSubsetFonts>()
                 })
        {
            if (setting != null &&
                to.ChildElements.All(_ => _.GetType() != setting.GetType()))
            {
                SchemaOrder.Place(to, setting.CloneNode(true));
            }
        }
    }
}
