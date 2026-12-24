#nullable enable

#region Namespaces

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;

#endregion

namespace DocumentFormat.OpenXml.Tests.Snippets;

/// <summary>
/// The code in readme.md. MarkdownSnippets copies each region into it when this project builds.
/// </summary>
public class ReadmeSnippets
{
    [Test]
    public async Task WordDocument()
    {
        var path = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid()}.docx");
        try
        {
            CreateDocument(path);
            ReadDocument(path);
            ValidateDocument(path);
            QueryDocument(path);
        }
        finally
        {
            File.Delete(path);
        }

        // Once from reading and once from querying, with no validation errors between them
        var lines = TestContext.Current!.GetStandardOutput().Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries);
        await Assert.That(lines).IsEquivalentTo(["Hello", "Hello"], CollectionOrdering.Matching);
    }

    private static void CreateDocument(string path)
    {
        #region CreateDocument

        using var document = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
        var mainPart = document.AddMainDocumentPart();
        mainPart.Document = new Document(
            new Body(
                new Paragraph(
                    new Run(
                        new Text("Hello")))));

        #endregion
    }

    private static void ReadDocument(string path)
    {
        #region ReadDocument

        using var document = WordprocessingDocument.Open(path, isEditable: false);
        var body = document.MainDocumentPart!.Document!.Body!;
        foreach (var paragraph in body.Elements<Paragraph>())
        {
            Console.WriteLine(paragraph.InnerText);
        }

        #endregion
    }

    private static void ValidateDocument(string path)
    {
        #region ValidateDocument

        using var document = WordprocessingDocument.Open(path, isEditable: false);
        var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
        foreach (var error in validator.Validate(document))
        {
            Console.WriteLine($"{error.Path?.XPath}: {error.Description}");
        }

        #endregion
    }

    private static void QueryDocument(string path)
    {
        #region QueryDocument

        using var document = WordprocessingDocument.Open(path, isEditable: false);
        var xml = document.MainDocumentPart!.GetXDocument();
        foreach (var text in xml.Descendants(W.t))
        {
            Console.WriteLine(text.Value);
        }

        #endregion
    }
}
