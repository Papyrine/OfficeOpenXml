using OfficeOpenXml.Word;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Keeps the widths that are stated in characters, which Word for East Asian languages does for
/// indents and for the grid of a page.
/// </summary>
/// <remarks>
/// A character is as wide as the text size of the default paragraph style, so appended content would
/// move when that style is larger or smaller in the document it goes to. Only the indents of the
/// first line don't depend on it. Word measures those with the text of the paragraph itself.
/// </remarks>
sealed class CharacterGrid
{
    // In 4096ths of a point, the unit of the grid.
    readonly int difference;
    readonly double width;
    readonly double factor;

    CharacterGrid(int difference, double width, double factor)
    {
        this.difference = difference;
        this.width = width;
        this.factor = factor;
    }

    internal static CharacterGrid None { get; } = new(0, 0, 1);

    internal static CharacterGrid Between(MainDocumentPart source, MainDocumentPart target)
    {
        var (sourceSize, sourceSpacing) = Read(source);
        var (targetSize, targetSpacing) = Read(target);

        // A style can be used in sections with different grids. The last one is a good guess, because
        // most documents have one.
        var space = 0d;
        var grid = source.Document?.Body?.Descendants<W.DocGrid>().LastOrDefault();
        if (grid?.Type?.Value == W.DocGridValues.LinesAndChars)
        {
            space = (grid.CharacterSpace?.Value ?? 0) / 4096d;
        }

        var sourceWidth = sourceSize + sourceSpacing + space;
        var targetWidth = targetSize + targetSpacing + space;
        var factor = grid?.Type?.Value == W.DocGridValues.SnapToChars ||
                     sourceWidth <= 0 ||
                     targetWidth <= 0
            ? 1
            : sourceWidth / targetWidth;
        return new((int) Math.Round((sourceSize - targetSize) * 4096), sourceWidth, factor);
    }

    internal bool IsNeeded => difference != 0 || factor != 1;

    internal void Apply(OpenXmlElement element)
    {
        switch (element)
        {
            // Other widths count once the one in characters is 0, and have no rounding that can move
            // a word to the next line. But not in a style, where a paragraph can state one of the
            // two. And not with a hanging indent in characters, because Word ignores them then.
            case W.Indentation {Parent: W.ParagraphProperties, FirstLineChars: not null, HangingChars: null} indentation
                when factor != 1:
                if (indentation.LeftChars is { Value: not 0 } left)
                {
                    indentation.Left = Measure(left);
                    indentation.LeftChars = 0;
                }

                if (indentation.RightChars is { Value: not 0 } right)
                {
                    indentation.Right = Measure(right);
                    indentation.RightChars = 0;
                }

                break;
            case W.Indentation indentation when factor != 1:
                indentation.LeftChars = Scale(indentation.LeftChars);
                indentation.RightChars = Scale(indentation.RightChars);
                indentation.StartCharacters = Scale(indentation.StartCharacters);
                indentation.EndCharacters = Scale(indentation.EndCharacters);
                break;
            // Here the characters fill cells, and the grid says how much wider those are than the
            // text of the default style.
            case W.DocGrid grid when difference != 0 && grid.Type?.Value == W.DocGridValues.SnapToChars:
                grid.CharacterSpace = (grid.CharacterSpace?.Value ?? 0) + difference;
                break;
        }
    }

    // From hundredths of a character to twentieths of a point.
    string Measure(Int32Value characters) =>
        Math.Round(characters.Value * width / 5).ToString(CultureInfo.InvariantCulture);

    Int32Value? Scale(Int32Value? characters) =>
        characters == null ? null : (int) Math.Round(characters.Value * factor);

    // Both in points.
    static (double Size, double Spacing) Read(MainDocumentPart main)
    {
        var root = main.StyleDefinitionsPart?.Styles;
        var styles = root?.Elements<W.Style>().ToList() ?? [];
        string? size = null;
        int? spacing = null;
        var visited = new HashSet<W.Style>();
        var style = StyleImporter.Default(styles, W.StyleValues.Paragraph, "Normal");
        while (style != null &&
               visited.Add(style))
        {
            size ??= style.StyleRunProperties?.FontSize?.Val?.Value;
            spacing ??= style.StyleRunProperties?.Spacing?.Val?.Value;
            var parent = style.BasedOn?.Val?.Value;
            style = styles.FirstOrDefault(_ => _.StyleId?.Value == parent);
        }

        var defaults = DefaultsDifference.RunDefaults(root?.DocDefaults);
        size ??= defaults.GetFirstChild<W.FontSize>()?.Val?.Value;
        spacing ??= defaults.GetFirstChild<W.Spacing>()?.Val?.Value;
        return (
            double.TryParse(size, NumberStyles.Float, CultureInfo.InvariantCulture, out var halfPoints) ? halfPoints / 2 : 10,
            (spacing ?? 0) / 20d);
    }
}
