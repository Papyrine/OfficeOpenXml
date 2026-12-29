using OfficeOpenXml.Office.PowerPoint.Y2022.M03.Main;
using OfficeOpenXml.Office.PowerPoint.Y2022.M08.Main;
using OfficeOpenXml.Office2021.PowerPoint.Comment;
using CommentPropertiesExtension = OfficeOpenXml.Presentation.CommentPropertiesExtension;
using ModernComment = OfficeOpenXml.Office2021.PowerPoint.Comment.Comment;

/// <summary>
/// PowerPoint writes the reactions to a comment in an extension of it. The schema files have the elements in the extension,
/// but not its uri, which PowerPoint always writes. So validation reported each one. It also reported every other extension
/// of a comment.
/// </summary>
public class CommentExtensionTests
{
    const string uri = "{57CB4572-C831-44C2-8A1C-0ADB6CCDFE69}";

    /// <summary>
    /// The comment is PowerPoint's. The reaction and an extension that PowerPoint doesn't know were written by hand, and
    /// PowerPoint wrote both again.
    /// </summary>
    [Test]
    public async Task ReadsWhatPowerPointWrites()
    {
        using var stream = GetStream(TestFiles.CommentReactions);
        using var document = PresentationDocument.Open(stream, false);
        var comment = GetComment(document);

        CommentPropertiesExtension[] extensions = [.. comment.GetFirstChild<CommentPropertiesExtensionList>()!.Elements<CommentPropertiesExtension>()];

        await Assert.That(extensions.Select(_ => _.Uri!.Value!)).IsEquivalentTo(
            [uri, "{11111111-2222-3333-4444-555555555555}"],
            CollectionOrdering.Matching);

        var reaction = extensions[0].Reactions!.Elements<Reaction>().Single();

        await Assert.That(reaction.Type!.Value).IsEqualTo("\U0001F44D");
        await Assert.That(reaction.Elements<ReactionInstance>().Single().AuthorId!.Value).IsEqualTo(comment.AuthorId!.Value);
        await Assert.That(extensions[0].TaskDetails).IsNull();
        await Assert.That(extensions[1].Reactions).IsNull();
        await Assert.That(extensions[1].FirstChild!.LocalName).IsEqualTo("thing");
    }

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Office2019)]
    [Arguments(FileFormatVersions.Office2021)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task DocumentThatPowerPointSavedIsValid(FileFormatVersions version)
    {
        using var stream = GetStream(TestFiles.CommentReactions);
        using var document = PresentationDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath} {_.Description}");

        await Assert.That(errors).IsEmpty();
    }

    [Test]
    public async Task RoundTrips()
    {
        var list = new CommentPropertiesExtensionList(
            new CommentPropertiesExtension
            {
                Uri = uri,
                Reactions = new(
                    new Reaction(
                        new ReactionInstance
                        {
                            Time = new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc),
                            AuthorId = "{75FE6900-6931-9958-D9EA-F22AF79F9D82}",
                        })
                    {
                        Type = "\U0001F44D"
                    }),
            });

        await Assert.That(Validate(list)).IsEmpty();

        var extension = new CommentPropertiesExtensionList(list.OuterXml).Elements<CommentPropertiesExtension>().Single();

        await Assert.That(extension.Uri!.Value).IsEqualTo(uri);
        await Assert.That(extension.Reactions!.Elements<Reaction>().Single().Type!.Value).IsEqualTo("\U0001F44D");
    }

    [Test]
    public async Task SettingAnElementReplacesTheEarlierOne()
    {
        var reactions = new Reactions();
        var extension = new CommentPropertiesExtension
        {
            Reactions = new(),
        };

        extension.Reactions = reactions;
        await Assert.That(extension.ChildElements.Single()).IsSameReferenceAs(reactions);

        extension.Reactions = null;
        await Assert.That(extension.HasChildren).IsFalse();

        extension.TaskDetails = new();
        await Assert.That(extension.ChildElements.Single()).IsTypeOf<TaskDetails>();
    }

    [Test]
    public async Task AnyExtensionIsValidWithAUri()
    {
        const string format =
            """
            <p188:extLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:ext{0}><any xmlns="urn:any"/></p:ext></p188:extLst>
            """;

        await Assert.That(Validate(new CommentPropertiesExtensionList(string.Format(format, " uri=\"x\"")))).IsEmpty();
        await Assert.That(Validate(new CommentPropertiesExtensionList(string.Format(format, "")))).IsEquivalentTo(["Sch_MissRequiredAttribute"]);
    }

    static ModernComment GetComment(PresentationDocument document) =>
        document.PresentationPart!.SlideParts.Single().commentParts.Single().CommentList!.Elements<ModernComment>().Single();

    static IEnumerable<string> Validate(OpenXmlElement element) =>
        new OpenXmlValidator(FileFormatVersions.Microsoft365)
            .Validate(element)
            .Select(_ => _.Id!);
}
