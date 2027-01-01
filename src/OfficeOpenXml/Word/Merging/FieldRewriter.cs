using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Makes links and fields follow the bookmarks and styles that got another name.
/// </summary>
/// <remarks>
/// A field names them in its instruction, such as <c>REF _Ref1 \h</c>. Word only looks at it when
/// the field is updated, so one that isn't changed shows the right text until then, and the text of
/// another document or an error after.
/// </remarks>
sealed class FieldRewriter(Func<string, string?> newBookmark, Func<string, string?> newStyle)
{
    internal void Apply(OpenXmlElement root)
    {
        var open = new Stack<Field>();
        foreach (var element in root.Descendants().ToList())
        {
            switch (element)
            {
                case W.Hyperlink { Anchor.Value: { } anchor } link:
                    if (newBookmark(anchor) is { } renamed)
                    {
                        link.Anchor = renamed;
                    }

                    break;
                case W.SimpleField { Instruction.Value: { } instruction } simple:
                    var rewritten = Rewrite(instruction);
                    if (rewritten != instruction)
                    {
                        simple.Instruction = rewritten;
                    }

                    break;
                case W.FieldChar character:
                    Apply(character, open);
                    break;
                case W.FieldCode code when open.Count > 0:
                    open.Peek().Codes.Add(code);
                    break;
            }
        }
    }

    sealed class Field
    {
        internal List<W.FieldCode> Codes { get; } = [];

        internal bool HasNested { get; set; }

        internal bool IsDone { get; set; }
    }

    void Apply(W.FieldChar character, Stack<Field> open)
    {
        var type = character.FieldCharType?.Value;
        if (type == W.FieldCharValues.Begin)
        {
            if (open.Count > 0 &&
                !open.Peek().IsDone)
            {
                open.Peek().HasNested = true;
            }

            open.Push(new());
            return;
        }

        if (open.Count == 0)
        {
            return;
        }

        var field = open.Peek();
        if (!field.IsDone)
        {
            field.IsDone = true;
            Rewrite(field);
        }

        if (type == W.FieldCharValues.End)
        {
            open.Pop();
        }
    }

    // Word splits an instruction over runs wherever it likes, so it is read as a whole. One with
    // another field inside can't be, because that field has its place between two of the pieces.
    void Rewrite(Field field)
    {
        if (field.HasNested)
        {
            foreach (var code in field.Codes)
            {
                Replace(code, Rewrite(code.Text));
            }

            return;
        }

        var instruction = string.Concat(field.Codes.Select(_ => _.Text));
        var rewritten = Rewrite(instruction);
        if (rewritten == instruction)
        {
            return;
        }

        Replace(field.Codes[0], rewritten);
        foreach (var code in field.Codes.Skip(1))
        {
            Replace(code, "");
        }
    }

    static void Replace(W.FieldCode code, string text)
    {
        if (code.Text == text)
        {
            return;
        }

        code.Text = text;
        code.Space = SpaceProcessingModeValues.Preserve;
    }

    readonly record struct Token(int Start, int Length, string Text);

    internal string Rewrite(string instruction)
    {
        var tokens = Tokens(instruction);
        if (tokens.Count == 0)
        {
            return instruction;
        }

        var replacements = new List<(Token Token, string Text)>();
        switch (tokens[0].Text.ToUpperInvariant())
        {
            case "REF" or "PAGEREF" or "NOTEREF" or "FTNREF":
                Bookmark(1);
                break;
            case "HYPERLINK":
                BookmarkAfter("\\l");
                break;
            case "INDEX":
                BookmarkAfter("\\b");
                break;
            case "TOC":
                BookmarkAfter("\\b");
                Styles();
                break;
            case "STYLEREF":
                Style(1);
                break;
            case "SEQ":
                Bookmark(2);
                break;
            default:
                // The name of a bookmark alone is a reference to it.
                Bookmark(0);
                break;
        }

        // From the end, so that the positions of the ones before stay right.
        var result = new StringBuilder(instruction);
        foreach (var (token, text) in replacements.OrderByDescending(_ => _.Token.Start))
        {
            var isQuoted = instruction[token.Start] == '"' || text.Contains(' ', StringComparison.Ordinal);
            result.Remove(token.Start, token.Length);
            result.Insert(token.Start, isQuoted ? "\"" + text + "\"" : text);
        }

        return result.ToString();

        void Bookmark(int index)
        {
            if (index < tokens.Count &&
                newBookmark(tokens[index].Text) is { } renamed)
            {
                replacements.Add((tokens[index], renamed));
            }
        }

        int After(string option)
        {
            var index = tokens.FindIndex(_ => string.Equals(_.Text, option, StringComparison.OrdinalIgnoreCase));
            return index < 0 ? tokens.Count : index + 1;
        }

        void BookmarkAfter(string option) =>
            Bookmark(After(option));

        // A digit is short for the heading style of that level.
        void Style(int index)
        {
            if (index >= tokens.Count)
            {
                return;
            }

            var name = tokens[index].Text;
            if (name.Length == 1 &&
                name[0] is >= '1' and <= '9')
            {
                name = "heading " + name;
            }

            if (newStyle(name) is { } renamed)
            {
                replacements.Add((tokens[index], renamed));
            }
        }

        // Names and levels in turns, such as "Title,1,Appendix,2". The language of Windows decides
        // whether they are separated by commas or semicolons.
        void Styles()
        {
            var index = After("\\t");
            if (index >= tokens.Count)
            {
                return;
            }

            var list = tokens[index].Text;
            var separator = list.Contains(';', StringComparison.Ordinal) ? ';' : ',';
            var parts = list.Split(separator);
            var changed = false;
            for (var part = 0; part < parts.Length; part += 2)
            {
                if (newStyle(parts[part].Trim()) is { } renamed)
                {
                    parts[part] = renamed;
                    changed = true;
                }
            }

            if (changed)
            {
                replacements.Add((tokens[index], string.Join(separator.ToString(), parts)));
            }
        }
    }

    static List<Token> Tokens(string instruction)
    {
        var tokens = new List<Token>();
        var position = 0;
        while (position < instruction.Length)
        {
            if (char.IsWhiteSpace(instruction[position]))
            {
                position++;
                continue;
            }

            var start = position;
            if (instruction[position] == '"')
            {
                // One that isn't closed goes on to the end.
                do
                {
                    position++;
                }
                while (position < instruction.Length &&
                       instruction[position] != '"');

                var text = instruction.Substring(start + 1, position - start - 1);
                position = Math.Min(position + 1, instruction.Length);
                tokens.Add(new(start, position - start, text));
                continue;
            }

            while (position < instruction.Length &&
                   !char.IsWhiteSpace(instruction[position]) &&
                   instruction[position] != '"')
            {
                position++;
            }

            tokens.Add(new(start, position - start, instruction.Substring(start, position - start)));
        }

        return tokens;
    }
}
