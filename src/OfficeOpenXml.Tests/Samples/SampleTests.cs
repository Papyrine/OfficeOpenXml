using OfficeOpenXml;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Tests;
using OfficeOpenXml.Validation;
using TUnit.Core.Enums;
using static OfficeOpenXml.Tests.TestAssets;

namespace Samples;

/// <summary>
/// Runs the samples. The files they make are kept in the Samples folder next to the tests, so that they can be opened in Office.
/// </summary>
public class SampleTests
{
    [Test]
    public async Task ThreadedComment()
    {
        var path = OutputPath("ThreadedComment.xlsx");
        ThreadedCommentSample.Create(path);

        using var document = SpreadsheetDocument.Open(path, false);
        var worksheetPart = document.WorkbookPart.WorksheetParts.Single();
        var comment = worksheetPart.WorksheetThreadedCommentsParts.Single().ThreadedComments.Single();
        await Assert.That(comment.InnerText).IsEqualTo("Ok, here's a threaded comment!");
        await AssertValid(document);
    }

    [Test]
    public async Task DocumentTask()
    {
        var path = CopyAsset(TestFiles.HelloWorldDocx, "DocumentTask.docx");
        DocumentTaskSample.AddDocumentTask(path);

        using var document = WordprocessingDocument.Open(path, false);
        await Assert.That(document.MainDocumentPart.DocumentTasksPart.Tasks.ChildElements).Count().IsEqualTo(1);
        await Assert.That(document.MainDocumentPart.WordprocessingCommentsPart.Comments.ChildElements).Count().IsEqualTo(1);
        await AssertValid(document);
    }

    [Test]
    public async Task NamedSheetView()
    {
        var path = CopyAsset(TestFiles.Spreadsheet, "NamedSheetView.xlsx");
        NamedSheetViewSample.InsertNamedSheetView(path);

        using var document = SpreadsheetDocument.Open(path, false);
        await Assert.That(document.WorkbookPart.WorksheetParts.SelectMany(_ => _.NamedSheetViewsParts)).Count().IsEqualTo(1);
        await AssertValid(document);
    }

    [Test]
    public async Task RichData()
    {
        var path = CopyAsset(TestFiles.Spreadsheet, "RichData.xlsx");
        RichDataSample.InsertRichData(path);

        using var document = SpreadsheetDocument.Open(path, false);
        await Assert.That(document.WorkbookPart.RdRichValueParts.Single().RichValueData.InnerText).Contains("Seattle");
        await AssertValid(document);
    }

    [Test]
    public async Task BlankPresentation()
    {
        var path = CreateBlankPresentation("BlankPresentation.pptx");

        using var document = PresentationDocument.Open(path, false);
        await Assert.That(document.PresentationPart.SlideParts).Count().IsEqualTo(1);
        await AssertValid(document);
    }

    [Test]
    public async Task SunburstChart()
    {
        var path = OutputPath("SunburstChart.pptx");
        SunburstChartSample.CreatePresentation(path);

        using var document = PresentationDocument.Open(path, false);
        await Assert.That(document.PresentationPart.SlideParts.Single().ExtendedChartParts).Count().IsEqualTo(1);
        await AssertValid(document);
    }

    [Test]
    public async Task AnimatedModel3D()
    {
        var path = CreateBlankPresentation("AnimatedModel3D.pptx");
        var png = CopyAsset(TestFiles.Image, "AnimatedModel3D.png");
        var glb = OutputPath("AnimatedModel3D.glb");
        WriteEmptyModel(glb);
        AnimatedModel3DSample.InsertAnimatedModel3D(path, png, glb);

        using var document = PresentationDocument.Open(path, false);
        await Assert.That(document.PresentationPart.SlideParts.Single().Model3DReferenceRelationshipParts).Count().IsEqualTo(1);
        await AssertValid(document);
    }

    [Test]
    [RunOn(OS.Windows)]
    public async Task Svg()
    {
        var path = CreateBlankPresentation("Svg.pptx");
        SvgSample.AddSvg(path, CopyContent("Dinosaur.svg", "Svg.svg"));
        await AssertHasSvg(path);
    }

    [Test]
    [RunOn(OS.Windows)]
    public async Task SvgLinqToXml()
    {
        var path = CopyContent("EmptySlide.pptx", "SvgLinqToXml.pptx");
        var svg = CopyContent("Dinosaur.svg", "SvgLinqToXml.svg");
        using (var stream = File.Open(path, FileMode.Open, FileAccess.ReadWrite))
        {
            SvgLinqToXmlSample.AddSvg(stream, svg, 0.5);
        }

        await AssertHasSvg(path);
    }

    [Test]
    [RunOn(OS.Windows)]
    public async Task SvgStronglyTyped()
    {
        var path = CopyContent("EmptySlide.pptx", "SvgStronglyTyped.pptx");
        var svg = CopyContent("Dinosaur.svg", "SvgStronglyTyped.svg");
        using (var stream = File.Open(path, FileMode.Open, FileAccess.ReadWrite))
        {
            SvgStronglyTypedSample.AddSvg(stream, svg, 0.5);
        }

        await AssertHasSvg(path);
    }

#if NETFRAMEWORK

    [Test]
    public void IsolatedStorage() =>
        new IsolatedStorageSample.Extension().Run();

    [Test]
    public async Task IsolatedStorageWithoutEvidence()
    {
        var extension = IsolatedStorageSample.CreateInHost<IsolatedStorageSample.Extension>("NoEvidence");
        await Assert.That(extension.Run).ThrowsExactly<System.IO.IsolatedStorage.IsolatedStorageException>();
    }

    [Test]
    public void IsolatedStorageWorkaround() =>
        IsolatedStorageSample.CreateInHost<IsolatedStorageSample.ExtensionWithAppDomain>("Workaround").Run();

#endif

    static async Task AssertHasSvg(string path)
    {
        using var document = PresentationDocument.Open(path, false);
        var types = document.PresentationPart.SlideParts.Single().ImageParts.Select(_ => _.ContentType).ToList();
        await Assert.That(types).Contains("image/png");
        await Assert.That(types).Contains("image/svg+xml");
        await AssertValid(document);
    }

    static async Task AssertValid(OpenXmlPackage package)
    {
        var errors = new OpenXmlValidator(FileFormatVersions.Microsoft365)
            .Validate(package)
            .Select(_ => $"{_.Part?.Uri} {_.Path?.XPath}: {_.Description}");
        await Assert.That(string.Join(Environment.NewLine, errors)).IsEmpty();
    }

    static string CreateBlankPresentation(string name)
    {
        var path = OutputPath(name);
        PowerPointUtils.CreatePresentation(path).Dispose();
        return path;
    }

    // Dinosaur.svg is from https://freesvg.org, under https://creativecommons.org/publicdomain/zero/1.0
    static string CopyContent(string content, string name)
    {
        var path = OutputPath(name);
        File.Copy(RepositoryFolder.PathOf($"src/OfficeOpenXml.Tests/Samples/Content/{content}"), path);
        return path;
    }

    static string CopyAsset(string asset, string name)
    {
        var path = OutputPath(name);
        using var source = GetStream(asset);
        using var target = File.Create(path);
        source.CopyTo(target);
        return path;
    }

    static string OutputPath(string name)
    {
        var folder = Path.Combine(AppContext.BaseDirectory, "Samples");
        Directory.CreateDirectory(folder);
        var path = Path.Combine(folder, name);
        File.Delete(path);
        return path;
    }

    // The smallest valid file: a header, and a chunk of JSON that has to be a multiple of four bytes long
    static void WriteEmptyModel(string path)
    {
        var json = Encoding.UTF8.GetBytes("""{"asset":{"version":"2.0"}} """);
        using var writer = new BinaryWriter(File.Create(path));
        writer.Write("glTF"u8.ToArray());
        writer.Write(2);
        writer.Write(20 + json.Length);
        writer.Write(json.Length);
        writer.Write("JSON"u8.ToArray());
        writer.Write(json);
    }
}
