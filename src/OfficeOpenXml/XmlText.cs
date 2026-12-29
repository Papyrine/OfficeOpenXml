/// <summary>
/// Text as it is written to XML. Some characters can't be in XML 1.0, not even as an entity such as <c>&amp;#x2;</c>, and
/// an <see cref="XmlWriter"/> throws for them. That was only noticed while saving, which could leave a file that can't be
/// opened.
/// </summary>
/// <remarks>
/// Excel can keep these characters, as <c>_x0002_</c>. Excel 16.0 writes and reads that in the text and the attributes of its
/// own elements: cells, names of sheets, notes and more. Word and PowerPoint would show it as it is, and leave the characters
/// out when they save a document. So does Excel for shapes and charts. This does the same.
/// </remarks>
static class XmlText
{
    /// <summary>
    /// Gets what to write for the text of an element, or of one of its attributes.
    /// </summary>
    [return: NotNullIfNotNull(nameof(text))]
    public static string? Get(string? text, OpenXmlElement element) =>
        text is null || !MayBeInvalid(text) ? text : Replace(text, element.NamespaceUri);

    /// <inheritdoc cref="Get(string?, OpenXmlElement)"/>
    [return: NotNullIfNotNull(nameof(text))]
    public static string? Get(string? text, string elementNamespace) =>
        text is null || !MayBeInvalid(text) ? text : Replace(text, elementNamespace);

    /// <summary>
    /// Gets the text without the characters that XML can't have, for what isn't in an element of Excel.
    /// </summary>
    [return: NotNullIfNotNull(nameof(text))]
    public static string? Remove(string? text) =>
        text is null ? null : XmlChars.Strip(text);

    /// <summary>
    /// Gets the target to write for a relationship. A URI can have any character as the code of its bytes, such as %02, so
    /// nothing is lost.
    /// </summary>
    public static Uri GetTarget(Uri target)
    {
        var text = target.OriginalString;
        if (XmlChars.IsValid(text))
        {
            return target;
        }

        var builder = new StringBuilder(text.Length + 2);
        foreach (var character in text)
        {
            if (XmlConvert.IsXmlChar(character) ||
                char.IsSurrogate(character))
            {
                builder.Append(character);
            }
            else
            {
                builder.Append(Uri.EscapeDataString(character.ToString()));
            }
        }

        // Half of a surrogate pair has no code, so that is removed
        return new(XmlChars.Strip(builder.ToString()), target.IsAbsoluteUri ? UriKind.Absolute : UriKind.Relative);
    }

    // Nearly every text is only made of the characters from the space to the surrogates. This is done for everything that is
    // written, and is faster than looking for the characters that aren't allowed. A line break is the most common exception.
    static bool MayBeInvalid(string text)
    {
#if NET
        // Most are shorter, and then this isn't faster than the loop. It also allocates until .NET has optimized it.
        if (text.Length >= 16)
        {
            return text.AsSpan().IndexOfAnyExceptInRange(' ', '\uD7FF') >= 0;
        }
#endif

        foreach (var character in text)
        {
            if (character is < ' ' or > '\uD7FF')
            {
                return true;
            }
        }

        return false;
    }

    static string Replace(string text, string elementNamespace)
    {
        var stripped = XmlChars.Strip(text);
        if (ReferenceEquals(stripped, text) ||
            !IsOfExcel(elementNamespace))
        {
            return stripped;
        }

        return Escape(text);
    }

    // The one of the standard, of strict documents, and those that Microsoft added
    static bool IsOfExcel(string elementNamespace) =>
        elementNamespace.Contains("/spreadsheetml/", StringComparison.Ordinal);

    static string Escape(string text)
    {
        var builder = new StringBuilder(text.Length + 6);
        for (var i = 0; i < text.Length; i++)
        {
            var character = text[i];
            if (XmlConvert.IsXmlChar(character))
            {
                builder.Append(character);
            }
            else if (i + 1 < text.Length &&
                     char.IsSurrogatePair(character, text[i + 1]))
            {
                builder.Append(character);
                builder.Append(text[++i]);
            }
            else if (character != '\0')
            {
                builder.Append("_x");
                builder.Append(((int) character).ToString("X4", CultureInfo.InvariantCulture));
                builder.Append('_');
            }

            // Excel can't keep the last one: it cuts off the text of a cell there, and doesn't open a file that has it in a
            // formula
        }

        return builder.ToString();
    }
}
