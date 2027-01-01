#region PowerPointUsings

using OfficeOpenXml.Office2016.Presentation.Command;
using OfficeOpenXml.Office2021.PowerPoint.Comment;
using OfficeOpenXml.Presentation;
using A = OfficeOpenXml.Drawing;
using Author = OfficeOpenXml.Office2021.PowerPoint.Comment.Author;
using Comment = OfficeOpenXml.Office2021.PowerPoint.Comment.Comment;
using CommentList = OfficeOpenXml.Office2021.PowerPoint.Comment.CommentList;
using P14 = OfficeOpenXml.Office2010.PowerPoint;

#endregion

namespace Snippets;

/// <summary>
/// The code in docs/HowToPowerPoint.md. MarkdownSnippets copies each region into it when this project builds.
/// It is based on Microsoft's samples, from https://github.com/OfficeDev/open-xml-docs under the MIT license.
/// </summary>
public class PowerPointGuide
{
    #region PowerPointGetSlides

    static IEnumerable<SlidePart> GetSlides(PresentationPart presentationPart) =>
        presentationPart.Presentation!.SlideIdList!
            .Elements<SlideId>()
            .Select(_ => (SlidePart) presentationPart.GetPartById(_.RelationshipId!.Value!));

    static IEnumerable<SlidePart> GetVisibleSlides(PresentationPart presentationPart) =>
        GetSlides(presentationPart)
            .Where(_ => _.Slide!.Show?.Value ?? true);

    #endregion

    [Test]
    public async Task Slides()
    {
        using var document = Open(TestFiles.Morph);
        var presentationPart = document.PresentationPart!;
        var slides = GetSlides(presentationPart).ToList();

        slides[1].Slide!.Show = false;
        MoveSlide(presentationPart, 0, 2);

        await Assert.That(GetSlides(presentationPart)).IsEquivalentTo([slides[1], slides[2], slides[0]], CollectionOrdering.Matching);
        await Assert.That(GetVisibleSlides(presentationPart)).IsEquivalentTo([slides[2], slides[0]], CollectionOrdering.Matching);
        await GuideAssert.IsValid(document);
    }

    #region PowerPointReadText

    // The text of each paragraph
    static IEnumerable<string> ReadText(OpenXmlElement element) =>
        element
            .Descendants<A.Paragraph>()
            .Select(_ => string.Concat(_.ChildElements.Select(ReadRun)))
            .Where(_ => _.Length > 0);

    static string? ReadRun(OpenXmlElement element) =>
        element switch
        {
            A.Run run => run.Text?.Text,
            // Such as the number of the slide
            A.Field field => field.Text?.Text,
            A.Break => "\n",
            _ => null
        };

    #endregion

    #region PowerPointReadTitle

    static string? ReadTitle(SlidePart slidePart)
    {
        var title = slidePart.Slide!
            .Descendants<Shape>()
            .FirstOrDefault(_ => IsPlaceholder(_, PlaceholderValues.Title) ||
                                 IsPlaceholder(_, PlaceholderValues.CenteredTitle));
        return title is null ? null : string.Join("\n", ReadText(title));
    }

    static bool IsPlaceholder(Shape shape, PlaceholderValues type) =>
        shape.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape?.Type?.Value == type;

    #endregion

    #region PowerPointReadNotes

    static string? ReadNotes(SlidePart slidePart)
    {
        // The page also has a picture of the slide, and often a header, a date and a number
        var notes = slidePart.NotesSlidePart?.NotesSlide?
            .Descendants<Shape>()
            .FirstOrDefault(_ => IsPlaceholder(_, PlaceholderValues.Body));
        return notes is null ? null : string.Join("\n", ReadText(notes));
    }

    #endregion

    static void WriteOutline(PresentationPart presentationPart)
    {
        #region PowerPointOutline

        foreach (var slidePart in GetSlides(presentationPart))
        {
            Console.WriteLine(ReadTitle(slidePart) ?? "No title");

            foreach (var text in ReadText(slidePart.Slide!))
            {
                Console.WriteLine($"  {text}");
            }
        }

        #endregion
    }

    [Test]
    public async Task Text()
    {
        using var document = Open(TestFiles.Morph);
        var presentationPart = document.PresentationPart!;
        var layoutPart = presentationPart.SlideMasterParts.First().SlideLayoutParts.First();
        var slidePart = InsertSlide(presentationPart, 1, layoutPart, "Results");
        slidePart.Slide!.Descendants<A.Paragraph>().Single().Append(
            new A.Break(),
            new A.Field(new A.Text("2"))
            {
                Id = "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}",
                Type = "slidenum"
            });

        await Assert.That(ReadTitle(slidePart)).IsEqualTo("Results\n2");
        await Assert.That(ReadNotes(slidePart)).IsNull();
        await GuideAssert.IsValid(document);

        WriteOutline(presentationPart);
        var lines = TestContext.Current!.GetStandardOutput().Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries);
        await Assert.That(lines).IsEquivalentTo(["No title", "Results", "2", "  Results", "2", "No title", "No title"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task TitlesAndNotes()
    {
        using var document = Open(TestFiles.O09_Performance_typical_pptx);
        var slides = GetSlides(document.PresentationPart!).ToList();

        await Verify(slides.Select(_ => new { Title = ReadTitle(_), Notes = ReadNotes(_) }));
    }

    static void ReadLinks(SlidePart slidePart)
    {
        #region PowerPointReadLinks

        foreach (var link in slidePart.HyperlinkRelationships.Where(_ => _.IsExternal))
        {
            Console.WriteLine(link.Uri);
        }

        #endregion
    }

    [Test]
    public async Task Links()
    {
        using var document = Open(TestFiles.Morph);
        var slidePart = GetSlides(document.PresentationPart!).First();
        slidePart.AddHyperlinkRelationship(new("https://github.com/"), isExternal: true);

        ReadLinks(slidePart);

        await Assert.That(TestContext.Current!.GetStandardOutput().Trim()).IsEqualTo("https://github.com/");
    }

    #region PowerPointInsertSlide

    static SlidePart InsertSlide(PresentationPart presentationPart, int index, SlideLayoutPart layoutPart, string title)
    {
        var slidePart = presentationPart.AddNewPart<SlidePart>();
        slidePart.AddPart(layoutPart);
        slidePart.Slide = new(
            new CommonSlideData(
                new ShapeTree(
                    new NonVisualGroupShapeProperties(
                        new NonVisualDrawingProperties
                        {
                            Id = 1,
                            Name = ""
                        },
                        new NonVisualGroupShapeDrawingProperties(),
                        new ApplicationNonVisualDrawingProperties()),
                    new GroupShapeProperties(),
                    // Its position, size and font come from the title of the layout
                    new Shape(
                        new NonVisualShapeProperties(
                            new NonVisualDrawingProperties
                            {
                                Id = 2,
                                Name = "Title"
                            },
                            new NonVisualShapeDrawingProperties(),
                            new ApplicationNonVisualDrawingProperties(
                                new PlaceholderShape
                                {
                                    Type = PlaceholderValues.Title
                                })),
                        new ShapeProperties(),
                        new TextBody(
                            new A.BodyProperties(),
                            new A.Paragraph(new A.Run(new A.Text(title))))))));

        var slideIds = presentationPart.Presentation!.SlideIdList ??= new();

        // The first ID that the format allows is 256
        var lastId = slideIds
            .Elements<SlideId>()
            .Select(_ => _.Id!.Value)
            .DefaultIfEmpty(255u)
            .Max();
        slideIds.InsertAt(
            new SlideId
            {
                Id = lastId + 1,
                RelationshipId = presentationPart.GetIdOfPart(slidePart)
            },
            index);

        return slidePart;
    }

    #endregion

    static SlidePart InsertWithLayout(PresentationPart presentationPart)
    {
        #region PowerPointInsertSlideUsage

        var layoutPart = presentationPart.SlideMasterParts
            .SelectMany(_ => _.SlideLayoutParts)
            .First(_ => _.SlideLayout!.Type?.Value == SlideLayoutValues.TitleOnly);
        var slidePart = InsertSlide(presentationPart, 1, layoutPart, "Results");

        #endregion

        return slidePart;
    }

    [Test]
    public async Task Insert()
    {
        using var document = Open(TestFiles.Morph);
        var presentationPart = document.PresentationPart!;

        var slidePart = InsertWithLayout(presentationPart);

        var slides = GetSlides(presentationPart).ToList();
        await Assert.That(slides).Count().IsEqualTo(4);
        await Assert.That(slides[1]).IsSameReferenceAs(slidePart);
        await Assert.That(ReadTitle(slidePart)).IsEqualTo("Results");
        await GuideAssert.IsValid(document);
    }

    #region PowerPointMoveSlide

    static void MoveSlide(PresentationPart presentationPart, int from, int to)
    {
        var slideIds = presentationPart.Presentation!.SlideIdList!;
        var slideId = slideIds.Elements<SlideId>().ElementAt(from);
        slideId.Remove();
        slideIds.InsertAt(slideId, to);
    }

    #endregion

    #region PowerPointDeleteSlide

    static void DeleteSlide(PresentationPart presentationPart, int index)
    {
        var presentation = presentationPart.Presentation!;
        var slideId = presentation.SlideIdList!.Elements<SlideId>().ElementAt(index);
        var relationshipId = slideId.RelationshipId!.Value!;

        // Custom shows have the slide by its relationship, and sections by its ID
        var inShows = presentation
            .Descendants<SlideListEntry>()
            .Where(_ => _.Id?.Value == relationshipId);
        var inSections = presentation
            .Descendants<P14.SectionSlideIdListEntry>()
            .Where(_ => _.Id?.Value == slideId.Id!.Value);
        foreach (var entry in inShows.Concat<OpenXmlElement>(inSections).ToList())
        {
            entry.Remove();
        }

        slideId.Remove();
        presentationPart.DeletePart(relationshipId);
    }

    #endregion

    [Test]
    public async Task Delete()
    {
        using var document = Open(TestFiles.Morph);
        var presentationPart = document.PresentationPart!;
        var presentation = presentationPart.Presentation!;
        var slides = GetSlides(presentationPart).ToList();
        presentation.CustomShowList = new(
            new CustomShow(
                new SlideList(
                    slides.Select(
                        _ => new SlideListEntry
                        {
                            Id = presentationPart.GetIdOfPart(_)
                        })))
            {
                Name = "Short",
                Id = 0
            });
        await GuideAssert.IsValid(document);

        DeleteSlide(presentationPart, 1);

        await Assert.That(GetSlides(presentationPart)).IsEquivalentTo([slides[0], slides[2]], CollectionOrdering.Matching);
        await Assert.That(presentationPart.SlideParts).Count().IsEqualTo(2);
        await Assert.That(presentation.Descendants<SlideListEntry>()).Count().IsEqualTo(2);
        await Assert.That(presentation.Descendants<P14.SectionSlideIdListEntry>().Select(_ => _.Id!.Value)).IsEquivalentTo([256u, 258u], CollectionOrdering.Matching);
        await GuideAssert.IsValid(document);
    }

    #region PowerPointSetFill

    static void SetFill(Shape shape, string color)
    {
        var properties = shape.ShapeProperties ??= new();

        // A shape can only have one fill
        foreach (var fill in properties.ChildElements.Where(_ => _ is A.NoFill or A.SolidFill or A.GradientFill or A.BlipFill or A.PatternFill or A.GroupFill).ToList())
        {
            fill.Remove();
        }

        // Puts it between the shape and its outline, where the schema wants it
        properties.AddChild(
            new A.SolidFill(
                new A.RgbColorModelHex
                {
                    Val = color
                }));
    }

    #endregion

    [Test]
    public async Task Fill()
    {
        using var document = Open(TestFiles.Morph);
        var shape = GetSlides(document.PresentationPart!).First().Slide!.Descendants<Shape>().First();
        shape.ShapeProperties!.Append(new A.NoFill(), new A.Outline());

        SetFill(shape, "4472C4");

        await Assert.That(shape.ShapeProperties.ChildElements.Select(_ => _.LocalName)).IsEquivalentTo(["xfrm", "prstGeom", "solidFill", "ln"], CollectionOrdering.Matching);
        await GuideAssert.IsValid(document);
    }

    #region PowerPointSetTransition

    static void SetTransition(Slide slide)
    {
        // A transition that older versions don't have is in an AlternateContent, next to one that they do
        var newer = slide
            .Elements<AlternateContent>()
            .Where(_ => _.Descendants<Transition>().Any())
            .ToList();
        foreach (var transition in newer)
        {
            transition.Remove();
        }

        slide.Transition = new(new FadeTransition())
        {
            Speed = TransitionSpeedValues.Slow,
            AdvanceOnClick = true,
            // Also goes to the next slide after 3 seconds
            AdvanceAfterTime = "3000"
        };
    }

    #endregion

    [Test]
    public async Task Transitions()
    {
        using var document = Open(TestFiles.Morph);
        var slide = GetSlides(document.PresentationPart!).First().Slide!;
        await Assert.That(slide.Elements<AlternateContent>()).Count().IsEqualTo(1);

        SetTransition(slide);
        SetTransition(slide);

        await Assert.That(slide.Descendants<Transition>()).Count().IsEqualTo(1);
        await GuideAssert.IsValid(document);
    }

    #region PowerPointAddComment

    static void AddComment(PresentationPart presentationPart, int slideIndex, string authorName, string text)
    {
        // The authors are in a part of the presentation
        var authorsPart = presentationPart.authorsPart ?? presentationPart.AddNewPart<PowerPointAuthorsPart>();
        var authors = authorsPart.AuthorList ??= new();
        var author = authors.Elements<Author>().FirstOrDefault(_ => _.Name?.Value == authorName) ??
                     authors.AppendChild(
                         new Author
                         {
                             Id = NewId(),
                             Name = authorName,
                             Initials = authorName[..1],
                             UserId = authorName,
                             ProviderId = "None"
                         });

        var slideId = presentationPart.Presentation!.SlideIdList!.Elements<SlideId>().ElementAt(slideIndex);
        var slidePart = (SlidePart) presentationPart.GetPartById(slideId.RelationshipId!.Value!);
        GetOrAddComments(slidePart).AppendChild(
            new Comment(
                // What the comment is about, which is the whole slide here
                new SlideMonikerList(
                    new DocumentMoniker(),
                    new SlideMoniker
                    {
                        CId = GetOrAddCreationId(slidePart.Slide!),
                        SldId = slideId.Id!.Value
                    }),
                new TextBodyType(
                    new A.BodyProperties(),
                    new A.ListStyle(),
                    new A.Paragraph(new A.Run(new A.Text(text)))))
            {
                Id = NewId(),
                AuthorId = author.Id!.Value,
                Created = DateTime.UtcNow
            });
    }

    static CommentList GetOrAddComments(SlidePart slidePart)
    {
        var commentPart = slidePart.commentParts.FirstOrDefault();
        if (commentPart is null)
        {
            commentPart = slidePart.AddNewPart<PowerPointCommentPart>();

            // The slide has to refer to its comments too. Its extensions are always the last child
            var slide = slidePart.Slide!;
            var extensions = slide.SlideExtensionList ?? slide.AppendChild(new SlideExtensionList());
            extensions.AppendChild(
                new SlideExtension(
                    new CommentRelationship
                    {
                        Id = slidePart.GetIdOfPart(commentPart)
                    })
                {
                    Uri = "{6950BFC3-D8DA-4A85-94F7-54DA5524770B}"
                });
        }

        return commentPart.CommentList ??= new();
    }

    // A second ID of the slide, which it keeps when it is copied to another presentation
    static uint GetOrAddCreationId(Slide slide)
    {
        var slideData = slide.CommonSlideData!;
        var creationId = slideData.Descendants<P14.CreationId>().FirstOrDefault();
        if (creationId is null)
        {
            creationId = new()
            {
                Val = (uint) new Random().Next(1, int.MaxValue)
            };
            slideData.CommonSlideDataExtensionList ??= new();
            slideData.CommonSlideDataExtensionList.AppendChild(
                new CommonSlideDataExtension(creationId)
                {
                    Uri = "{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"
                });
        }

        return creationId.Val!.Value;
    }

    static string NewId() =>
        Guid.NewGuid().ToString("B").ToUpperInvariant();

    #endregion

    static void ReadComments(PresentationPart presentationPart)
    {
        #region PowerPointReadComments

        var authors = presentationPart.authorsPart?.AuthorList?.Elements<Author>().ToList() ?? [];

        foreach (var slidePart in GetSlides(presentationPart))
        {
            foreach (var comment in slidePart.commentParts.SelectMany(_ => _.CommentList!.Elements<Comment>()))
            {
                var author = authors.FirstOrDefault(_ => _.Id?.Value == comment.AuthorId?.Value);
                var text = comment.GetFirstChild<TextBodyType>();
                Console.WriteLine($"{author?.Name}: {text?.InnerText}");
            }
        }

        #endregion
    }

    #region PowerPointDeleteComments

    static void DeleteComments(PresentationPart presentationPart, string authorName)
    {
        var author = presentationPart.authorsPart?.AuthorList?
            .Elements<Author>()
            .FirstOrDefault(_ => _.Name?.Value == authorName);
        if (author is null)
        {
            return;
        }

        var comments = presentationPart.SlideParts
            .SelectMany(_ => _.commentParts)
            .SelectMany(_ => _.CommentList!.Elements<Comment>())
            .Where(_ => _.AuthorId?.Value == author.Id?.Value)
            .ToList();
        foreach (var comment in comments)
        {
            // Its replies are in it, so they are deleted as well
            comment.Remove();
        }
    }

    #endregion

    [Test]
    [Arguments(TestFiles.Morph)]
    [Arguments(TestFiles.Autosave)]
    public async Task Comments(string name)
    {
        using var document = Open(name);
        var presentationPart = document.PresentationPart!;

        AddComment(presentationPart, 0, "Maria", "First");
        AddComment(presentationPart, 0, "Jose", "Second");
        AddComment(presentationPart, 0, "Maria", "Third");

        await Assert.That(presentationPart.authorsPart!.AuthorList!.Elements<Author>()).Count().IsEqualTo(2);
        var slide = GetSlides(presentationPart).First().Slide!;
        await Assert.That(slide.Descendants<CommentRelationship>()).Count().IsEqualTo(1);
        var creationId = slide.Descendants<P14.CreationId>().Single();
        await Assert.That(presentationPart.SlideParts.SelectMany(_ => _.commentParts).Single().CommentList!.Descendants<SlideMoniker>().All(_ => _.CId!.Value == creationId.Val!.Value)).IsTrue();
        await GuideAssert.IsValid(document);

        DeleteComments(presentationPart, "Jose");
        ReadComments(presentationPart);

        var lines = TestContext.Current!.GetStandardOutput().Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries);
        await Assert.That(lines).IsEquivalentTo(["Maria: First", "Maria: Third"], CollectionOrdering.Matching);
        await GuideAssert.IsValid(document);
    }

    [Test]
    public async Task CommentsOfPowerPoint()
    {
        using var document = Open(TestFiles.CommentReactions);

        ReadComments(document.PresentationPart!);

        await Assert.That(TestContext.Current!.GetStandardOutput()).Contains(": ");
    }

    static PresentationDocument Open(string name) =>
        PresentationDocument.Open(GetStream(name, isEditable: true), isEditable: true);
}
