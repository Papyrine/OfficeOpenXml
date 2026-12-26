
/// <summary>
/// The line between the two APIs, pinned.
/// </summary>
/// <remarks>
/// Building and reading are separate types on purpose. Most of what this fixture asserts is
/// enforced by the compiler rather than at run time — <c>DocumentView.Open(...).Body.Paragraphs</c>
/// yields a <see cref="ParagraphView"/>, which has no <c>AddBookmark</c>, no <c>AddRun</c> and no
/// settable format — so what is left to test is that each API does its own job.
/// </remarks>
public class OpenModeTests
{
    [Test]
    public async Task ReadingReads()
    {
        using var read = WDocumentView.Open(Source());

        await Assert.That(read.Body.Paragraphs.Select(_ => _.Text)).IsEquivalentTo(["original"], CollectionOrdering.Matching);
        await Assert.That(read.Text).IsEqualTo("original");
    }

    [Test]
    public async Task OpenForAppendOverBytesJustWorks()
    {
        // A MemoryStream constructed over a byte array is fixed-length, so the obvious
        // Document.OpenForAppend(new MemoryStream(bytes)) fails on the first write. The byte[]
        // overload exists so a template loaded from bytes does not have to know that.
        Assert.ThrowsExactly<NotSupportedException>(
            () =>
            {
                using var broken = WDocument.OpenForAppend(new MemoryStream(Source()));
                broken.Body.Paragraph("appended");
                broken.Save();
            });

        using var document = WDocument.OpenForAppend(Source());
        document.Body.Paragraph("appended");

        using var read = WDocumentView.Open(document.ToArray());
        await Assert.That(read.Body.Paragraphs.Select(_ => _.Text)).IsEquivalentTo(["original", "appended"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task OpenForAppendWritesAddedContentAndLeavesTheRestAlone()
    {
        var stream = Expandable(Source());
        byte[] result;
        using (var document = WDocument.OpenForAppend(stream))
        {
            document.Body.Paragraph("appended");
            result = document.ToArray();
        }

        using var read = WDocumentView.Open(result);
        await Assert.That(read.Body.Paragraphs.Select(_ => _.Text)).IsEquivalentTo(["original", "appended"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task FormattingSetOnContentAddedToAnExistingDocumentIsWritten()
    {
        var stream = Expandable(Source());
        byte[] result;
        using (var document = WDocument.OpenForAppend(stream))
        {
            var paragraph = document.Body.AddParagraph("added");
            paragraph.Format.Alignment = WParagraphAlignment.Center;
            result = document.ToArray();
        }

        using var read = WDocumentView.Open(result);
        var added = read.Body.Paragraphs.Last();
        await Assert.That(added.Text).IsEqualTo("added");
        await Assert.That(added.Format.Alignment).IsEqualTo(WParagraphAlignment.Center);
    }

    [Test]
    public async Task AViewCanBeTakenOfADocumentStillBeingBuilt()
    {
        using var document = WDocument.Create();
        document.Body.Paragraph("first");

        using (var view = WDocumentView.Of(document))
        {
            await Assert.That(view.Body.Text).IsEqualTo("first");
        }

        // Disposing the view does not close the document it was taken of, so building continues.
        document.Body.Paragraph("second");
        using var after = WDocumentView.Of(document);
        await Assert.That(after.Body.Paragraphs.Select(_ => _.Text)).IsEquivalentTo(["first", "second"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task BuildingAndReadingDoNotShareTypes()
    {
        // The guarantee, stated as a test because the compiler enforces it silently. A view is not
        // a builder and cannot be handed to one, which is what makes "change this and save it"
        // unwritable rather than merely undocumented.
        await Assert.That(typeof(WParagraphView).IsAssignableTo(typeof(WParagraph))).IsFalse();
        await Assert.That(typeof(WParagraph).IsAssignableTo(typeof(WParagraphView))).IsFalse();

        await Assert.That(typeof(WParagraphView).GetMethod("AddRun")).IsNull();
        await Assert.That(typeof(WParagraphView).GetMethod("AddBookmark")).IsNull();
        await Assert.That(typeof(WParagraphView).GetMethod("AddImage")).IsNull();

        // And the other direction: a builder has nothing to enumerate, so there is no way to reach
        // content already in the file through it.
        await Assert.That(typeof(WBody).GetProperty("Paragraphs")).IsNull();
        await Assert.That(typeof(WTable).GetProperty("Rows")).IsNull();
        await Assert.That(typeof(WRow).GetProperty("Cells")).IsNull();
    }

    [Test]
    public async Task ReadFormattingIsNotSettable()
    {
        // IFontView and friends carry the same properties as their mutable counterparts with the
        // setters removed, so formatting read off a document cannot be assigned to by mistake.
        foreach (var property in typeof(IWFontView).GetProperties())
        {
            await Assert.That(property.CanWrite).IsFalse().Because(property.Name);
        }

        foreach (var property in typeof(IWParagraphFormatView).GetProperties())
        {
            await Assert.That(property.CanWrite).IsFalse().Because(property.Name);
        }
    }

    static MemoryStream Expandable(byte[] bytes)
    {
        var stream = new MemoryStream();
        stream.Write(bytes, 0, bytes.Length);
        stream.Position = 0;
        return stream;
    }

    static byte[] Source()
    {
        using var document = WDocument.Create();
        document.Body.Paragraph("original");
        return document.ToArray();
    }
}
