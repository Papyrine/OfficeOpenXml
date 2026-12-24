#nullable enable

using System.Xml.Linq;
using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests.Snippets;

/// <summary>
/// The code in docs/Features.md. MarkdownSnippets copies each region into it when this project builds.
/// </summary>
public class FeatureSnippets
{
    [Test]
    public async Task Disposable()
    {
        using (var package = CreateDocument())
        {
            OpenXmlPart part = package.AddMainDocumentPart();

            #region DisposableFeature

            package.Features.GetRequired<IDisposableFeature>()
                .Register(() => Console.WriteLine("The package was disposed"));

            part.Features.GetRequired<IDisposableFeature>()
                .Register(() => Console.WriteLine("The part was removed or closed"));

            #endregion
        }

        var output = TestContext.Current!.GetStandardOutput();
        await Assert.That(output).Contains("The package was disposed");
        await Assert.That(output).Contains("The part was removed or closed");
    }

    [Test]
    public async Task PackageEvents()
    {
        using (var package = CreateDocument())
        {
            #region PackageEventsFeature

            package.AddPackageEventsFeature();

            var feature = package.Features.GetRequired<IPackageEventsFeature>();
            feature.Change += _ => Console.WriteLine($"Package: {_.Type}");

            #endregion

            package.AddMainDocumentPart();
            package.Save();
        }

        await Assert.That(TestContext.Current!.GetStandardOutput()).Contains("Package: ");
    }

    [Test]
    public async Task PartEvents()
    {
        using var package = CreateDocument();

        #region PartEventsFeature

        package.AddPartEventsFeature();

        var feature = package.Features.GetRequired<IPartEventsFeature>();
        feature.Change += _ => Console.WriteLine($"{_.Argument.Uri}: {_.Type}");

        #endregion

        package.AddMainDocumentPart();

        await Assert.That(TestContext.Current!.GetStandardOutput()).Contains("/word/document.xml: Created");
    }

    [Test]
    public async Task PartRootEvents()
    {
        using var package = CreateDocument();
        var part = package.AddMainDocumentPart();

        #region PartRootEventsFeature

        part.AddPartRootEventsFeature();

        var feature = part.Features.GetRequired<IPartRootEventsFeature>();
        feature.Change += _ => Console.WriteLine($"{_.Argument.Uri}: {_.Type}");

        #endregion

        part.Document = new Document(new Body());

        await Assert.That(TestContext.Current!.GetStandardOutput()).Contains("/word/document.xml: ");
    }

    [Test]
    public async Task ParagraphId()
    {
        using var document = CreateDocument();

        #region ParagraphIdFeature

        document.AddParagraphIdFeature();

        var part = document.AddMainDocumentPart();
        var body = new Body();
        part.Document = new Document(body);

        var paragraph = new Paragraph();

        // Sets paragraph.ParagraphId to a unique, valid value
        body.AddChild(paragraph);

        #endregion

        await Assert.That(paragraph.ParagraphId).IsNotNull();
    }

    [Test]
    public async Task SharedParagraphId()
    {
        using var document1 = CreateDocument();
        using var document2 = CreateDocument();

        #region SharedParagraphIdFeature

        var shared = document1
            .AddSharedParagraphIdFeature()
            .Add(document2);

        var part1 = document1.AddMainDocumentPart();
        var body1 = new Body();
        part1.Document = new Document(body1);
        var paragraph1 = new Paragraph();
        body1.AddChild(paragraph1);

        var part2 = document2.AddMainDocumentPart();
        var body2 = new Body();
        part2.Document = new Document(body2);

        // The other document already uses this id, so adding the paragraph gives it a new one
        var paragraph2 = new Paragraph { ParagraphId = paragraph1.ParagraphId };
        body2.AddChild(paragraph2);

        #endregion

        await Assert.That(paragraph2.ParagraphId).IsNotEqualTo(paragraph1.ParagraphId);
        await Assert.That(shared.Count).IsEqualTo(2);
    }

    [Test]
    public async Task SetXElement()
    {
        using var document = CreateDocument();
        var part = document.AddMainDocumentPart();

        #region SetXElement

        var element = new XElement(
            W.document,
            new XAttribute(XNamespace.Xmlns + "w", W.w),
            new XElement(
                W.body,
                new XElement(
                    W.p,
                    new XElement(
                        W.r,
                        new XElement(W.t, "Hello World!")))));

        part.SetXElement(element);

        #endregion

        await Assert.That(part.Document!.InnerText).IsEqualTo("Hello World!");
    }

    private static WordprocessingDocument CreateDocument() =>
        WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
}
