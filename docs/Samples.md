# Samples

The samples are in [`src/OfficeOpenXml.Tests/Samples`](/src/OfficeOpenXml.Tests/Samples), and run as tests:

```
dotnet test --project src/OfficeOpenXml.Tests -c Release -f net11.0 --treenode-filter "/*/Samples/SampleTests/*"
```

The files they make are kept in `artifacts/bin/OfficeOpenXml.Tests/release_net11.0/Samples`, so that they can be opened in Office.


## Threaded comments in Excel

A threaded comment needs a person as its author, and a normal comment on the same cell for versions of Excel that don't have threaded comments. Each of them is in its own part.

<!-- snippet: AddThreadedComment -->
<a id='snippet-AddThreadedComment'></a>
```cs
static void AddThreadedComment(WorkbookPart workbookPart, WorksheetPart worksheetPart, string cell, string text)
{
    var personId = NewId();
    var commentId = NewId();

    // The user id and provider come from the identity service of the organization.
    // CT_Person in [MS-XLSX] has the formats. With PeoplePicker, the id is an email address.
    workbookPart.AddNewPart<WorkbookPersonPart>().PersonList = new(
        new Person
        {
            Id = personId,
            DisplayName = "Jose Contoso",
            UserId = "j.contoso@example.com",
            ProviderId = "PeoplePicker"
        });

    // The comment that older versions of Excel show. The author name links it to the threaded comment
    worksheetPart.AddNewPart<WorksheetCommentsPart>().Comments = new(
        new Authors(new Author($"tc={commentId}")),
        new CommentList(
            new Comment(new CommentText(new Text($"Comment: {text}")))
            {
                Reference = cell,
                AuthorId = 0,
                ShapeId = 0,
                Guid = commentId
            }));

    worksheetPart.AddNewPart<WorksheetThreadedCommentsPart>().ThreadedComments = new(
        new ThreadedComment(new ThreadedCommentText(text))
        {
            Id = commentId,
            Ref = cell,
            PersonId = personId,
            DT = DateTime.UtcNow
        });
}

static string NewId() =>
    $"{{{Guid.NewGuid().ToString().ToUpperInvariant()}}}";
```
<sup><a href='/src/OfficeOpenXml.Tests/Samples/ThreadedCommentSample.cs#L28-L71' title='Snippet source file'>snippet source</a> | <a href='#snippet-AddThreadedComment' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The normal comment also needs a VML drawing for the box that it is shown in. The [full sample](/src/OfficeOpenXml.Tests/Samples/ThreadedCommentSample.cs) has one.


## SVG images in PowerPoint

Office needs a PNG of the image as well as the SVG. The picture refers to the PNG, and an extension inside it refers to the SVG.

This makes the PNG with the [Svg](https://www.nuget.org/packages/Svg) package, which only works on Windows. `A` and `P` are aliases for `OfficeOpenXml.Drawing` and `OfficeOpenXml.Presentation`.

<!-- snippet: AddSvg -->
<a id='snippet-AddSvg'></a>
```cs
public static void AddSvg(string presentationPath, string svgPath)
{
    using var document = PresentationDocument.Open(presentationPath, true);
    var presentationPart = document.PresentationPart!;
    var slideId = presentationPart.Presentation!.SlideIdList!.Elements<P.SlideId>().First();
    var slidePart = (SlidePart) presentationPart.GetPartById(slideId.RelationshipId!);

    // PowerPoint shows the PNG where it can't show the SVG
    var pngPart = slidePart.AddImagePart(ImagePartType.Png);
    using (var bitmap = SvgDocument.Open(svgPath).Draw())
    using (var png = new MemoryStream())
    {
        bitmap.Save(png, ImageFormat.Png);
        png.Position = 0;
        pngPart.FeedData(png);
    }

    var svgPart = slidePart.AddImagePart(ImagePartType.Svg);
    using (var svg = File.OpenRead(svgPath))
    {
        svgPart.FeedData(svg);
    }

    var shapes = slidePart.Slide!.CommonSlideData!.ShapeTree!;
    var nextId = shapes.Descendants<P.NonVisualDrawingProperties>().Max(_ => _.Id!.Value) + 1;
    shapes.AppendChild(
        new P.Picture(
            new P.NonVisualPictureProperties(
                new P.NonVisualDrawingProperties
                {
                    Id = nextId,
                    Name = "Picture 1"
                },
                new P.NonVisualPictureDrawingProperties(
                    new A.PictureLocks
                    {
                        NoChangeAspect = true
                    }),
                new P.ApplicationNonVisualDrawingProperties()),
            new P.BlipFill(
                new A.Blip(
                    new A.BlipExtensionList(
                        new A.BlipExtension(
                            new SVGBlip
                            {
                                Embed = slidePart.GetIdOfPart(svgPart)
                            })
                        {
                            // Office looks for the SVG in the extension with this id
                            Uri = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
                        }))
                {
                    Embed = slidePart.GetIdOfPart(pngPart)
                },
                new A.Stretch(new A.FillRectangle())),
            new P.ShapeProperties(
                new A.Transform2D(
                    new A.Offset
                    {
                        X = 5638800,
                        Y = 2971800
                    },
                    new A.Extents
                    {
                        Cx = 914400,
                        Cy = 914400
                    }),
                new A.PresetGeometry(new A.AdjustValueList())
                {
                    Preset = A.ShapeTypeValues.Rectangle
                })));
}
```
<sup><a href='/src/OfficeOpenXml.Tests/Samples/SvgSample.cs#L17-L92' title='Snippet source file'>snippet source</a> | <a href='#snippet-AddSvg' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

There is also a version that centers the image on the slide, both [with the typed classes](/src/OfficeOpenXml.Tests/Samples/SvgStronglyTypedSample.cs) and [with LINQ to XML](/src/OfficeOpenXml.Tests/Samples/SvgLinqToXmlSample.cs).


## Document tasks in Word

A task is stored as the history of what happened to it. This one is created, assigned and given a title. Each task belongs to a comment.

<!-- snippet: AddDocumentTask -->
<a id='snippet-AddDocumentTask'></a>
```cs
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
```
<sup><a href='/src/OfficeOpenXml.Tests/Samples/DocumentTaskSample.cs#L34-L91' title='Snippet source file'>snippet source</a> | <a href='#snippet-AddDocumentTask' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The [full sample](/src/OfficeOpenXml.Tests/Samples/DocumentTaskSample.cs) also adds the comment, which mentions the person that the task is assigned to.


## More samples

| Sample | What it shows |
|---|---|
| [Animated 3D model](/src/OfficeOpenXml.Tests/Samples/AnimatedModel3DSample.cs) | Adds an animated 3D model to a slide, from a `.glb` file and a `.png` of it |
| [Named sheet view](/src/OfficeOpenXml.Tests/Samples/NamedSheetViewSample.cs) | Adds a [named sheet view](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/78cf20a1-2551-45c6-86bf-f1e92bd5fc39) to a worksheet. Only Excel on the web shows them |
| [Rich data](/src/OfficeOpenXml.Tests/Samples/RichDataSample.cs) | Adds a [linked data type](https://support.microsoft.com/en-us/office/what-linked-data-types-are-available-in-excel-6510ab58-52f6-4368-ba0f-6a76c0190772) to a cell, with all of the [rich data](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4f1ecded-a988-4361-a6ca-62a789f3e095) parts that it needs |
| [Sunburst chart](/src/OfficeOpenXml.Tests/Samples/SunburstChartSample.cs) | Creates a presentation with one of the chart types that Office 2016 added |
| [New presentation](/src/OfficeOpenXml.Tests/Samples/PowerPointUtils.cs) | Creates a presentation with one empty slide, and the layout, master and theme that it needs |

For writing to streams, see the examples in [Streaming](Streaming.md).
