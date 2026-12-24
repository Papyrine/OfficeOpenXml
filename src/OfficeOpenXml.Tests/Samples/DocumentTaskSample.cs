// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;
using OfficeOpenXml.Features;
using OfficeOpenXml.Office2021.DocumentTasks;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Wordprocessing;
using Task = OfficeOpenXml.Office2021.DocumentTasks.Task;

namespace Samples;

/// <summary>
/// Adds a paragraph to a Word document, with a comment that mentions someone and a task that is assigned to them.
/// </summary>
public static class DocumentTaskSample
{
    public static void AddDocumentTask(string path)
    {
        using var document = WordprocessingDocument.Open(path, true);
        document.AddParagraphIdFeature();
        var mainPart = document.MainDocumentPart;

        var commentId = "3";
        var comment = " Here's another sentence that is just too long. Shorten it please.";

        // Word needs the ids, providers and names of real users, which a directory service has. These are only examples.
        var john = new User("S::john.doe@contoso.com::3063813b-f01d-4030-9808-501a178e7963", "John Doe", "AD", "john.doe@contoso.com");
        var jane = new User("S::jane.doe@contoso.com::ec6240b1-52a3-46dd-9697-ef7bcc7a29e8", "Jane Doe", "AD", "jane.doe@contoso.com");

        AddParagraphWithComment(mainPart, commentId, "The introduction to this article.");
        AddMentionComment(mainPart, commentId, comment, john, jane);
        AddTask(mainPart, "546836446", $"{jane.Mention} {comment}", jane, john);
    }

    #region AddDocumentTask

    static void AddTask(MainDocumentPart mainPart, string commentId, string title, User assignee, User assigner)
    {
        var tasksPart = mainPart.AddNewPart<DocumentTasksPart>();
        tasksPart.Tasks = new(
            new Task(
                new TaskAnchor(
                    new CommentAnchor
                    {
                        Id = commentId
                    }),
                new TaskHistory(
                    CreateEvent(commentId, assigner, new TaskCreateEventInfo()),
                    CreateEvent(
                        commentId,
                        assigner,
                        new AssignTaskUser
                        {
                            UserId = assignee.Id,
                            UserProvider = assignee.Provider,
                            UserName = assignee.Name
                        }),
                    CreateEvent(
                        commentId,
                        assigner,
                        new TaskTitleEventInfo
                        {
                            Title = title
                        })))
            {
                Id = NewId()
            });
    }

    static TaskHistoryEvent CreateEvent(string commentId, User user, OpenXmlElement change) =>
        new(
            new AttributionTaskUser
            {
                UserId = user.Id,
                UserProvider = user.Provider,
                UserName = user.Name
            },
            new TaskAnchor(
                new CommentAnchor
                {
                    Id = commentId
                }),
            change)
        {
            Id = NewId(),
            Time = DateTime.UtcNow
        };

    static string NewId() =>
        $"{{{Guid.NewGuid().ToString().ToUpperInvariant()}}}";

    #endregion

    // The id has to be unique in the comments part
    static void AddParagraphWithComment(MainDocumentPart mainPart, string commentId, string text)
    {
        // The section properties have to stay last
        var body = mainPart.Document.Body;
        body.InsertBefore(
            new Paragraph(
                new CommentRangeStart
                {
                    Id = commentId
                },
                new Run(new Text(text)),
                new CommentRangeEnd
                {
                    Id = commentId
                },
                new Run(
                    new CommentReference
                    {
                        Id = commentId
                    })),
            body.GetFirstChild<SectionProperties>());
    }

    static void AddMentionComment(MainDocumentPart mainPart, string commentId, string text, User author, User mentioned)
    {
        var commentsPart = mainPart.AddNewPart<WordprocessingCommentsPart>();
        commentsPart.Comments = new(
            new Comment(
                new Paragraph(
                    CreateFieldRun(FieldCharValues.Begin),
                    new Run(
                        new FieldCode($" HYPERLINK \"mailto:{mentioned.Email}\"")
                        {
                            Space = SpaceProcessingModeValues.Preserve
                        }),
                    new BookmarkStart
                    {
                        Id = "2",
                        Name = "_@_0FD9AD1E39C946AB9F9E1352162C9910Z"
                    },
                    CreateFieldRun(FieldCharValues.Separate),
                    new BookmarkEnd
                    {
                        Id = "2"
                    },
                    new Run(
                        new RunProperties(
                            new RunStyle
                            {
                                Val = "Mention"
                            },
                            new NoProof()),
                        new Text(mentioned.Mention)),
                    CreateFieldRun(FieldCharValues.End),
                    new Run(
                        new Text(text)
                        {
                            Space = SpaceProcessingModeValues.Preserve
                        }),
                    new Run(new AnnotationReferenceMark()))
                {
                    // Changes when the text does. Word uses this one for text that it hasn't changed yet
                    TextId = "77777777"
                })
            {
                Id = commentId,
                Author = author.Name,
                Date = DateTime.UtcNow,
                Initials = author.Initials
            });
    }

    static Run CreateFieldRun(FieldCharValues type) =>
        new(
            new RunProperties(
                new Color
                {
                    Val = "2B579A"
                },
                new Shading
                {
                    Val = ShadingPatternValues.Clear,
                    Color = "auto",
                    Fill = "E6E6E6"
                }),
            new FieldChar
            {
                FieldCharType = type
            });

    class User(string id, string name, string provider, string email)
    {
        public string Id { get; } = id;

        public string Name { get; } = name;

        public string Provider { get; } = provider;

        public string Email { get; } = email;

        public string Mention => $"@{Name}";

        public string Initials => string.Concat(Name.Split(' ').Select(_ => _[0]));
    }
}
