using OfficeOpenXml.Word;
using W = OfficeOpenXml.Wordprocessing;
using W15 = OfficeOpenXml.Office2013.Word;

/// <summary>
/// Adds the comments on appended content, with their replies, whether they are resolved, and who
/// wrote them.
/// </summary>
sealed class CommentImporter(Document target, MainDocumentPart source, Action<OpenXmlElement, OpenXmlPart, OpenXmlPart> rewrite)
{
    readonly Dictionary<string, string> ids = [];
    readonly Dictionary<string, int> marks = [];
    readonly Dictionary<string, string> paragraphIds = new(StringComparer.OrdinalIgnoreCase);
    readonly HashSet<string> authors = new(StringComparer.Ordinal);
    int nextId = -1;

    /// <summary>
    /// The id that a comment has in the target. It is added there when this is called first.
    /// </summary>
    internal string Map(string id)
    {
        if (!ids.TryGetValue(id, out var mapped))
        {
            mapped = Add(CommentsWith(id).FirstOrDefault());
            ids.Add(id, mapped);
        }

        return mapped;
    }

    /// <summary>
    /// The id for the mark of a comment in the text.
    /// </summary>
    /// <remarks>
    /// Some documents have several comments with one id, and a mark for each. Word opens those, but
    /// takes a document with two marks for one comment for corrupt.
    /// </remarks>
    internal string MapMark(string id)
    {
        marks.TryGetValue(id, out var count);
        marks[id] = count + 1;
        if (count > 0 &&
            CommentsWith(id).ElementAtOrDefault(count) is { } other)
        {
            return Add(other);
        }

        return Map(id);
    }

    IEnumerable<W.Comment> CommentsWith(string id) =>
        source.WordprocessingCommentsPart?
            .Comments?
            .Elements<W.Comment>()
            .Where(_ => _.Id?.Value == id) ?? [];

    // Also for an id without a comment, because the target can have one under it.
    string Add(W.Comment? comment)
    {
        var part = target.MainPart.WordprocessingCommentsPart ??
                   target.MainPart.AddNewPart<WordprocessingCommentsPart>();
        var root = part.Comments ??= new();
        if (nextId < 0)
        {
            nextId = root
                .Elements<W.Comment>()
                .Select(_ => int.TryParse(_.Id?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) ? number : 0)
                .DefaultIfEmpty(-1)
                .Max() + 1;
        }

        var mapped = nextId.ToString(CultureInfo.InvariantCulture);
        nextId++;
        if (comment == null)
        {
            return mapped;
        }

        var sourcePart = source.WordprocessingCommentsPart!;
        var copy = (W.Comment) comment.CloneNode(true);
        copy.Id = mapped;
        rewrite(copy, sourcePart, part);
        NamespaceImporter.Merge(sourcePart.Comments, root, [copy]);
        root.AppendChild(copy);

        // Replies name a comment by the id of its last paragraph.
        if (LastParagraphId(comment) is { } from &&
            LastParagraphId(copy) is { } to)
        {
            paragraphIds[from] = to;
        }

        if (comment.Author?.Value is { } author)
        {
            authors.Add(author);
        }

        return mapped;
    }

    static string? LastParagraphId(W.Comment comment) =>
        comment
            .Elements<W.Paragraph>()
            .LastOrDefault()?
            .ParagraphId?
            .Value;

    /// <summary>
    /// Adds what is known about the comments in other parts.
    /// </summary>
    internal void Finish()
    {
        AddThreads();
        AddAuthors();
    }

    void AddThreads()
    {
        var sourcePart = source.WordprocessingCommentsExPart;
        var threads = sourcePart?
            .CommentsEx?
            .Elements<W15.CommentEx>()
            .Where(_ => _.ParaId?.Value is { } id && paragraphIds.ContainsKey(id))
            .ToList();
        if (threads is not { Count: > 0 })
        {
            return;
        }

        var part = target.MainPart.WordprocessingCommentsExPart ??
                   target.MainPart.AddNewPart<WordprocessingCommentsExPart>();
        var root = part.CommentsEx ??= new();
        NamespaceImporter.Merge(sourcePart!.CommentsEx, root, []);
        foreach (var thread in threads)
        {
            var copy = (W15.CommentEx) thread.CloneNode(true);
            copy.ParaId = paragraphIds[thread.ParaId!.Value!];
            copy.ParaIdParent = null;
            if (thread.ParaIdParent?.Value is { } parent &&
                paragraphIds.TryGetValue(parent, out var mapped))
            {
                copy.ParaIdParent = mapped;
            }

            root.AppendChild(copy);
        }
    }

    void AddAuthors()
    {
        var sourcePart = source.WordprocessingPeoplePart;
        var people = sourcePart?
            .People?
            .Elements<W15.Person>()
            .Where(_ => _.Author?.Value is { } author && authors.Contains(author))
            .ToList();
        if (people is not { Count: > 0 })
        {
            return;
        }

        var part = target.MainPart.WordprocessingPeoplePart ??
                   target.MainPart.AddNewPart<WordprocessingPeoplePart>();
        var root = part.People ??= new();
        NamespaceImporter.Merge(sourcePart!.People, root, []);
        foreach (var person in people)
        {
            if (root.Elements<W15.Person>().All(_ => _.Author?.Value != person.Author!.Value))
            {
                root.AppendChild(person.CloneNode(true));
            }
        }
    }
}
