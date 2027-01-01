# How to read and change PowerPoint presentations

Examples with the element classes in `OfficeOpenXml.Presentation`. Those for text and colors are in `OfficeOpenXml.Drawing`, which is `A` in the code.

This guide is based on [Microsoft's documentation](https://learn.microsoft.com/en-us/office/open-xml/presentation/overview) of the Open XML SDK, from [OfficeDev/open-xml-docs](https://github.com/OfficeDev/open-xml-docs). The text is new, and the code is adapted to this library and tested with it.

* [How a presentation is structured](#how-a-presentation-is-structured)
* [Create a presentation](#create-a-presentation)
* Slides: [list](#list-the-slides), [add](#add-a-slide), [move](#move-a-slide), [delete](#delete-a-slide)
* Read: [text](#read-the-text-of-a-slide), [titles](#read-the-title-of-a-slide), [notes](#read-the-notes-of-a-slide), [links](#read-the-links-of-a-slide)
* Change: [color of a shape](#change-the-color-of-a-shape), [transition](#set-the-transition-of-a-slide)
* Comments: [add](#add-a-comment), [read](#read-comments), [delete](#delete-the-comments-of-one-author)

For opening and saving, and for properties such as the title, see [Opening files and working with parts](HowToPackages.md). For SVG images, see [Samples](Samples.md#svg-images-in-powerpoint).

The code uses `OfficeOpenXml`, `OfficeOpenXml.Packaging` and these. Most of them are only for comments:

<!-- snippet: PowerPointUsings -->
<a id='snippet-PowerPointUsings'></a>
```cs
using OfficeOpenXml.Office2016.Presentation.Command;
using OfficeOpenXml.Office2021.PowerPoint.Comment;
using OfficeOpenXml.Presentation;
using A = OfficeOpenXml.Drawing;
using Author = OfficeOpenXml.Office2021.PowerPoint.Comment.Author;
using Comment = OfficeOpenXml.Office2021.PowerPoint.Comment.Comment;
using CommentList = OfficeOpenXml.Office2021.PowerPoint.Comment.CommentList;
using P14 = OfficeOpenXml.Office2010.PowerPoint;
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L1-L12' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointUsings' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## How a presentation is structured

| Part | What it has |
|---|---|
| `PresentationPart` | The list of slides, their size, sections and custom shows |
| `SlidePart` | The shapes of one slide |
| `SlideLayoutPart` | The layout that a slide uses, such as "Title and Content" |
| `SlideMasterPart` | What the layouts have in common: the formats of titles and text, the background and the theme |
| `NotesSlidePart` | The notes of one slide |
| `ThemePart` | Colors and fonts |

Every slide needs a layout, every layout a master, and every master a theme.

A title or other text on a slide is usually a placeholder. It only has the text, and gets its position, size and font from the placeholder of the same type in the layout, which gets them from the master. So these are often missing in the XML of a slide.


## Create a presentation

A presentation needs at least a master, a layout and a theme, which are long. It is easier to create an empty presentation in PowerPoint, with the layouts and theme that are wanted, and [start from a copy of it](HowToPackages.md#start-from-a-template).

To have everything in code, see [`PowerPointUtils`](/src/OfficeOpenXml.Tests/Samples/PowerPointUtils.cs), or the `StreamingPresentationBuilder` in [`OfficeOpenXml.Streaming`](Streaming.md#presentation).


## List the slides

The slides are in the order of `SlideIdList`. `PresentationPart.SlideParts` can have another one.

<!-- snippet: PowerPointGetSlides -->
<a id='snippet-PowerPointGetSlides'></a>
```cs
static IEnumerable<SlidePart> GetSlides(PresentationPart presentationPart) =>
    presentationPart.Presentation!.SlideIdList!
        .Elements<SlideId>()
        .Select(_ => (SlidePart) presentationPart.GetPartById(_.RelationshipId!.Value!));

static IEnumerable<SlidePart> GetVisibleSlides(PresentationPart presentationPart) =>
    GetSlides(presentationPart)
        .Where(_ => _.Slide!.Show?.Value ?? true);
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L22-L33' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointGetSlides' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Slides that are hidden have `show="0"`. Use `Count()` to get the number of slides.


## Read the text of a slide

<!-- snippet: PowerPointReadText -->
<a id='snippet-PowerPointReadText'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L50-L69' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointReadText' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`element` can be a slide, a shape, or a cell of a table. The text comes in the order of the shapes in the file, which is from back to front and not from top to bottom. Text in charts and SmartArt is in other parts.


## Read the title of a slide

<!-- snippet: PowerPointReadTitle -->
<a id='snippet-PowerPointReadTitle'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L71-L85' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointReadTitle' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Together, these write the titles and texts of the whole presentation:

<!-- snippet: PowerPointOutline -->
<a id='snippet-PowerPointOutline'></a>
```cs
foreach (var slidePart in GetSlides(presentationPart))
{
    Console.WriteLine(ReadTitle(slidePart) ?? "No title");

    foreach (var text in ReadText(slidePart.Slide!))
    {
        Console.WriteLine($"  {text}");
    }
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L102-L114' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointOutline' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## Read the notes of a slide

<!-- snippet: PowerPointReadNotes -->
<a id='snippet-PowerPointReadNotes'></a>
```cs
static string? ReadNotes(SlidePart slidePart)
{
    // The page also has a picture of the slide, and often a header, a date and a number
    var notes = slidePart.NotesSlidePart?.NotesSlide?
        .Descendants<Shape>()
        .FirstOrDefault(_ => IsPlaceholder(_, PlaceholderValues.Body));
    return notes is null ? null : string.Join("\n", ReadText(notes));
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L87-L98' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointReadNotes' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## Read the links of a slide

<!-- snippet: PowerPointReadLinks -->
<a id='snippet-PowerPointReadLinks'></a>
```cs
foreach (var link in slidePart.HyperlinkRelationships.Where(_ => _.IsExternal))
{
    Console.WriteLine(link.Uri);
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L152-L159' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointReadLinks' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

A link to another slide isn't in this list, because its relationship leads to that slide. To find the text of a link, look for the `A.HyperlinkOnClick` with the same `Id` as the relationship.


## Add a slide

<!-- snippet: PowerPointInsertSlide -->
<a id='snippet-PowerPointInsertSlide'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L174-L230' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointInsertSlide' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The layout is one that the presentation already has. Their names depend on the language of PowerPoint, so this looks for the type:

<!-- snippet: PowerPointInsertSlideUsage -->
<a id='snippet-PowerPointInsertSlideUsage'></a>
```cs
var layoutPart = presentationPart.SlideMasterParts
    .SelectMany(_ => _.SlideLayoutParts)
    .First(_ => _.SlideLayout!.Type?.Value == SlideLayoutValues.TitleOnly);
var slidePart = InsertSlide(presentationPart, 1, layoutPart, "Results");
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L234-L241' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointInsertSlideUsage' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Layouts that were made by hand often have no type. Find those by `SlideLayout.CommonSlideData.Name`.

If the presentation has sections, this doesn't add the slide to one.


## Move a slide

<!-- snippet: PowerPointMoveSlide -->
<a id='snippet-PowerPointMoveSlide'></a>
```cs
static void MoveSlide(PresentationPart presentationPart, int from, int to)
{
    var slideIds = presentationPart.Presentation!.SlideIdList!;
    var slideId = slideIds.Elements<SlideId>().ElementAt(from);
    slideId.Remove();
    slideIds.InsertAt(slideId, to);
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L261-L271' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointMoveSlide' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Sections have a list of their own slides, which this doesn't change.


## Delete a slide

<!-- snippet: PowerPointDeleteSlide -->
<a id='snippet-PowerPointDeleteSlide'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L273-L297' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointDeleteSlide' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

If another slide has a link to this one, remove that as well. Its relationship keeps the part of the deleted slide in the file.


## Change the color of a shape

<!-- snippet: PowerPointSetFill -->
<a id='snippet-PowerPointSetFill'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L329-L350' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointSetFill' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

For a color that changes with the theme, use `A.SchemeColor`, for example with `A.SchemeColorValues.Accent2`.


## Set the transition of a slide

<!-- snippet: PowerPointSetTransition -->
<a id='snippet-PowerPointSetTransition'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L365-L388' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointSetTransition' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## Add a comment

This adds a modern comment, which has replies and can be resolved. Versions of PowerPoint before modern comments don't show them. A moniker is what PowerPoint calls the element that says what a comment is about.

<!-- snippet: PowerPointAddComment -->
<a id='snippet-PowerPointAddComment'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L404-L494' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointAddComment' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## Read comments

<!-- snippet: PowerPointReadComments -->
<a id='snippet-PowerPointReadComments'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L498-L512' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointReadComments' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The older comments are in `SlidePart.SlideCommentsPart`, with their authors in `PresentationPart.CommentAuthorsPart`.


## Delete the comments of one author

<!-- snippet: PowerPointDeleteComments -->
<a id='snippet-PowerPointDeleteComments'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Snippets/PowerPointGuide.cs#L515-L539' title='Snippet source file'>snippet source</a> | <a href='#snippet-PowerPointDeleteComments' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->
