using OfficeOpenXml.Spreadsheet;

// System.IO.Packaging can't read a link whose target isn't a URI, so on .NET the target is replaced by a made-up
// address while the document is open. Whatever is written has to have the target itself.
public class MalformedUriTargetTests
{
    const string target = "mailto:one@";
    const string added = "https://example.com/";

    // Saving wrote the made-up address, and the target only came back when the document was closed
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task SavingKeepsTheTarget(bool readFirst)
    {
        using var stream = (MemoryStream) GetStream(TestFiles.Malformed_uri_xlsx, isEditable: true);

        using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
        {
            if (readFirst)
            {
                await Assert.That(Link(document)).IsEqualTo(target);
            }

            for (var i = 0; i < 2; i++)
            {
                document.Save();

                await Assert.That(ExternalTargets(stream.ToArray())).IsEquivalentTo([target], CollectionOrdering.Matching);
                await Assert.That(Link(document)).IsEqualTo(target);
            }
        }

        await Assert.That(ExternalTargets(stream.ToArray())).IsEquivalentTo([target], CollectionOrdering.Matching);
    }

    // Once a relationship of a part is added or removed, System.IO.Packaging writes all of them again when the
    // document is closed. That replaced the target that had just been put back, and the link was lost.
    [Test]
    public Task AddingALinkKeepsTheTarget() =>
        ChangeAndClose(_ => _.AddHyperlinkRelationship(new(added), true), [target, added]);

    [Test]
    public Task AddingALinkAndSavingKeepsTheTarget() =>
        ChangeAndClose(
            _ =>
            {
                _.AddHyperlinkRelationship(new(added), true);
                _.OpenXmlPackage.Save();
            },
            [target, added]);

    [Test]
    public Task AddingAPartKeepsTheTarget() =>
        ChangeAndClose(_ => _.AddNewPart<DrawingsPart>(), [target]);

    [Test]
    public Task DeletingAPartKeepsTheTarget() =>
        ChangeAndClose(_ => _.DeletePart(_.SpreadsheetPrinterSettingsParts.Single()), [target]);

    [Test]
    public Task DeletingTheLinkRemovesTheTarget() =>
        ChangeAndClose(_ => _.DeleteReferenceRelationship(_.HyperlinkRelationships.Single()), []);

    // Nothing is left to put the target back in
    [Test]
    public Task DeletingAllRelationships() =>
        ChangeAndClose(
            _ =>
            {
                _.DeleteReferenceRelationship(_.HyperlinkRelationships.Single());
                _.DeletePart(_.SpreadsheetPrinterSettingsParts.Single());
            },
            []);

    static async Task ChangeAndClose(Action<WorksheetPart> change, string[] expected)
    {
        using var stream = (MemoryStream) GetStream(TestFiles.Malformed_uri_xlsx, isEditable: true);

        using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
        {
            change(document.WorkbookPart!.WorksheetParts.Single());
        }

        await Assert.That(ExternalTargets(stream.ToArray())).IsEquivalentTo(expected, CollectionOrdering.Matching);
    }

    // The clone got the made-up address, and kept it
    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task CloningToAStreamKeepsTheTarget(bool isEditable)
    {
        using var source = GetStream(TestFiles.Malformed_uri_xlsx, isEditable);
        using var document = SpreadsheetDocument.Open(source, isEditable);
        using var stream = new MemoryStream();

        using (var clone = document.Clone(stream))
        {
            await Assert.That(clone.FileOpenAccess).IsEqualTo(isEditable ? FileAccess.ReadWrite : FileAccess.Read);
            await Assert.That(Link(clone)).IsEqualTo(target);

            // The stream is complete as soon as there is a clone, so it is right from then on
            await Assert.That(ExternalTargets(stream.ToArray())).IsEquivalentTo([target], CollectionOrdering.Matching);
        }

        await Assert.That(ExternalTargets(stream.ToArray())).IsEquivalentTo([target], CollectionOrdering.Matching);
        await Assert.That(Link(document)).IsEqualTo(target);
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task CloningToAFileKeepsTheTarget(bool isEditable)
    {
        using var source = GetStream(TestFiles.Malformed_uri_xlsx, isEditable);
        using var document = SpreadsheetDocument.Open(source, isEditable);
        using var file = TemporaryFile.Create();

        using (var clone = document.Clone(file.Path))
        {
            await Assert.That(clone.FileOpenAccess).IsEqualTo(isEditable ? FileAccess.ReadWrite : FileAccess.Read);
            await Assert.That(Link(clone)).IsEqualTo(target);
        }

        await Assert.That(ExternalTargets(File.ReadAllBytes(file.Path))).IsEquivalentTo([target], CollectionOrdering.Matching);
    }

    [Test]
    public async Task CloningACloneKeepsTheTarget()
    {
        using var source = GetStream(TestFiles.Malformed_uri_xlsx);
        using var document = SpreadsheetDocument.Open(source, isEditable: false);
        using var stream = new MemoryStream();

        using (var first = document.Clone())
        using (var second = first.Clone(stream))
        {
            await Assert.That(Link(second)).IsEqualTo(target);
        }

        await Assert.That(ExternalTargets(stream.ToArray())).IsEquivalentTo([target], CollectionOrdering.Matching);
    }

    // The Uri of such a link carries the made-up address, which is what the other document got
    [Test]
    public async Task CopyingTheLinkToAnotherDocumentKeepsTheTarget()
    {
        using var source = GetStream(TestFiles.Malformed_uri_xlsx);
        using var document = SpreadsheetDocument.Open(source, isEditable: false);
        var uri = document.WorkbookPart!.WorksheetParts.Single().HyperlinkRelationships.Single().Uri;

        using var stream = new MemoryStream();

        using (var other = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = other.AddWorkbookPart();
            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();

            worksheetPart.Worksheet = new(new SheetData());
            workbookPart.Workbook = new(new Sheets(new Sheet
            {
                Name = "Sheet1",
                SheetId = 1,
                Id = workbookPart.GetIdOfPart(worksheetPart),
            }));

            worksheetPart.AddHyperlinkRelationship(uri, true);

            // The stream isn't looked at here: on .NET Framework, a new document can't be read from it before
            // it is closed
            other.Save();

            await Assert.That(Link(other)).IsEqualTo(target);

            worksheetPart.AddHyperlinkRelationship(new(added), true);
        }

        await Assert.That(ExternalTargets(stream.ToArray())).IsEquivalentTo([target, added], CollectionOrdering.Matching);
    }

    static readonly OpenSettings olderLevel = new() {CompatibilityLevel = CompatibilityLevel.Version_2_20};

    // A document with this level doesn't replace such targets, and doesn't put them back. The clone got the made-up
    // address, and kept it.
    [Test]
    public async Task CloningToAnOlderCompatibilityLevelThrows()
    {
        using var source = GetStream(TestFiles.Malformed_uri_xlsx);
        using var document = SpreadsheetDocument.Open(source, isEditable: false);
        using var file = TemporaryFile.Create();
        using var packageStream = new MemoryStream();
        using var package = Package.Open(packageStream, FileMode.Create);

        OpenXmlPackageException[] exceptions =
        [
            Assert.ThrowsExactly<OpenXmlPackageException>(() => document.Clone(new MemoryStream(), true, olderLevel)),
            Assert.ThrowsExactly<OpenXmlPackageException>(() => document.Clone(file.Path, true, olderLevel)),
            Assert.ThrowsExactly<OpenXmlPackageException>(() => document.Clone(package, olderLevel)),
        ];

        foreach (var exception in exceptions)
        {
            await Assert.That(exception.Message).Contains($"'{target}'");
        }

        // The file isn't in use anymore
        File.Delete(file.Path);
    }

    [Test]
    public async Task CloningToAnOlderCompatibilityLevelWithoutTheLink()
    {
        using var source = GetStream(TestFiles.Malformed_uri_xlsx, isEditable: true);
        using var stream = new MemoryStream();

        using (var document = SpreadsheetDocument.Open(source, isEditable: true))
        {
            var worksheetPart = document.WorkbookPart!.WorksheetParts.Single();

            worksheetPart.DeleteReferenceRelationship(worksheetPart.HyperlinkRelationships.Single());
            worksheetPart.AddHyperlinkRelationship(new(added), true);
            document.Clone(stream, true, olderLevel).Dispose();
        }

        await Assert.That(ExternalTargets(stream.ToArray())).IsEquivalentTo([added], CollectionOrdering.Matching);
    }

    // Nothing is added, so the document can still be used and saved
    [Test]
    public async Task CopyingTheLinkToAnOlderCompatibilityLevelThrows()
    {
        using var source = GetStream(TestFiles.Malformed_uri_xlsx);
        using var document = SpreadsheetDocument.Open(source, isEditable: false);
        var uri = document.WorkbookPart!.WorksheetParts.Single().HyperlinkRelationships.Single().Uri;

        using var stream = (MemoryStream) GetStream(TestFiles.Basicspreadsheet, isEditable: true);

        using (var other = SpreadsheetDocument.Open(stream, isEditable: true, olderLevel))
        {
            var worksheetPart = other.WorkbookPart!.WorksheetParts.First();

            Assert.ThrowsExactly<OpenXmlPackageException>(() => worksheetPart.AddHyperlinkRelationship(uri, true));
            Assert.ThrowsExactly<OpenXmlPackageException>(() => worksheetPart.AddExternalRelationship("https://example.com/type", uri));

            await Assert.That(worksheetPart.HyperlinkRelationships).IsEmpty();
            await Assert.That(worksheetPart.ExternalRelationships).IsEmpty();

            worksheetPart.AddHyperlinkRelationship(new(added), true);
        }

        await Assert.That(ExternalTargets(stream.ToArray())).IsEquivalentTo([added], CollectionOrdering.Matching);
    }

    // Saving puts the target back. Before the next change to the relationships, the package has to get the
    // address again that it can read.
    [Test]
    public async Task ChangingRelationshipsAfterSaving()
    {
        using var stream = (MemoryStream) GetStream(TestFiles.Malformed_uri_xlsx, isEditable: true);

        using (var document = SpreadsheetDocument.Open(stream, isEditable: true))
        {
            var worksheetPart = document.WorkbookPart!.WorksheetParts.Single();

            document.Save();
            worksheetPart.AddHyperlinkRelationship(new(added), true);
            document.Save();

            await Assert.That(ExternalTargets(stream.ToArray())).IsEquivalentTo([target, added], CollectionOrdering.Matching);

            worksheetPart.DeletePart(worksheetPart.SpreadsheetPrinterSettingsParts.Single());
            document.Save();

            await Assert.That(ExternalTargets(stream.ToArray())).IsEquivalentTo([target, added], CollectionOrdering.Matching);

            var links = worksheetPart.HyperlinkRelationships.Select(_ => _.Uri.ToString()).ToList();

            await Assert.That(links).IsEquivalentTo([target, added], CollectionOrdering.Matching);
        }

        await Assert.That(ExternalTargets(stream.ToArray())).IsEquivalentTo([target, added], CollectionOrdering.Matching);

        stream.Position = 0;

        using var saved = SpreadsheetDocument.Open(stream, isEditable: false);
        var read = saved.WorkbookPart!.WorksheetParts.Single().HyperlinkRelationships.Select(_ => _.Uri.ToString()).ToList();

        await Assert.That(read).IsEquivalentTo([target, added], CollectionOrdering.Matching);
    }

    static string Link(SpreadsheetDocument document) =>
        document.WorkbookPart!.WorksheetParts.Single().HyperlinkRelationships.Single().Uri.ToString();

    // The targets as they are in the package. Opening the document would hide what was replaced.
    static List<string> ExternalTargets(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes);
        using var package = Package.Open(stream, FileMode.Open, FileAccess.Read);

        var targets = new List<string>();

        foreach (var part in package.GetParts())
        {
            if (!PackUriHelper.IsRelationshipPartUri(part.Uri))
            {
                continue;
            }

            using var partStream = part.GetStream(FileMode.Open, FileAccess.Read);

            foreach (var relationship in XDocument.Load(partStream).Root!.Elements())
            {
                if ((string?) relationship.Attribute("TargetMode") == "External")
                {
                    targets.Add(relationship.Attribute("Target")!.Value);
                }
            }
        }

        return targets;
    }
}
