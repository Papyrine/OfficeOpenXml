using OfficeOpenXml.Word;
using M = OfficeOpenXml.Math;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Gives a document that has no content yet the settings that change how the pages of the first
/// appended one look.
/// </summary>
/// <remarks>
/// They are once per document, so they can't be added to one with content: that would look different
/// afterwards. What the empty document states itself stays, such as its compatibility mode.
/// </remarks>
static class SettingsImporter
{
    internal static void Import(MainDocumentPart source, Document target)
    {
        if (source.DocumentSettingsPart?.Settings is not { } settings)
        {
            return;
        }

        var existing = target.RequireSettings();
        foreach (var setting in settings.ChildElements)
        {
            if (setting is W.Compatibility compatibility)
            {
                var known = existing.GetFirstChild<W.Compatibility>();
                if (known == null)
                {
                    known = new();
                    SchemaOrder.Place(existing, known);
                }

                Merge(compatibility, known);
                continue;
            }

            if (IsAboutPages(setting) &&
                existing.ChildElements.All(_ => _.GetType() != setting.GetType()))
            {
                SchemaOrder.Place(existing, setting.CloneNode(true));
            }
        }
    }

    static void Merge(W.Compatibility compatibility, W.Compatibility existing)
    {
        foreach (var setting in compatibility.ChildElements)
        {
            // Betas of Word wrote some in a namespace of their own. Word calls a file corrupt when it
            // has one without saying that it can be ignored.
            if (setting.NamespaceUri == existing.NamespaceUri &&
                !existing.ChildElements.Any(_ => IsSame(_, setting)))
            {
                SchemaOrder.Add(existing, setting.CloneNode(true));
            }
        }
    }

    // The newer ones are all the same element, with a name.
    static bool IsSame(OpenXmlElement one, OpenXmlElement other)
    {
        if (one is W.CompatibilitySetting setting &&
            other is W.CompatibilitySetting otherSetting)
        {
            return setting.Name?.InnerText == otherSetting.Name?.InnerText;
        }

        return one.GetType() == other.GetType();
    }

    static bool IsAboutPages(OpenXmlElement setting) =>
        setting is
            W.MirrorMargins or
            W.AlignBorderAndEdges or
            W.BordersDoNotSurroundHeader or
            W.BordersDoNotSurroundFooter or
            W.GutterAtTop or
            W.BookFoldPrinting or
            W.BookFoldReversePrinting or
            W.BookFoldPrintingSheets or
            W.PrintTwoOnOne or
            W.DisplayBackgroundShape or
            W.DefaultTabStop or
            W.AutoHyphenation or
            W.ConsecutiveHyphenLimit or
            W.HyphenationZone or
            W.DoNotHyphenateCaps or
            W.CharacterSpacingControl or
            W.NoPunctuationKerning or
            W.StrictFirstAndLastChars or
            W.NoLineBreaksAfterKinsoku or
            W.NoLineBreaksBeforeKinsoku or
            M.MathProperties;
}
