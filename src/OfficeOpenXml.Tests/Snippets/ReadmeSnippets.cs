// The readme shows these, so the one that is also a global using stays
// ReSharper disable RedundantUsingDirective
#region Namespaces

using OfficeOpenXml.Linq;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Wordprocessing;

#endregion
// ReSharper restore RedundantUsingDirective

namespace Snippets;

/// <summary>
/// The code in readme.md. MarkdownSnippets copies each region into it when this project builds.
/// This is outside the OfficeOpenXml namespace so that it needs the same usings as the code of a reader.
/// </summary>
public class ReadmeSnippets
{
    [Test]
    public async Task WordDocument()
    {
        using var file = new TempFile(".docx");
        CreateDocument(file);
        ReadDocument(file);
        ValidateDocument(file);
        QueryDocument(file);

        // Once from reading and once from querying, with no validation errors between them
        var lines = TestContext.Current!.GetStandardOutput().Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries);
        await Assert.That(lines).IsEquivalentTo(["Hello", "Hello"], CollectionOrdering.Matching);
    }

    static void CreateDocument(string path)
    {
        #region CreateDocument

        using var document = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
        var mainPart = document.AddMainDocumentPart();
        mainPart.Document = new(
            new Body(
                new Paragraph(
                    new Run(
                        new Text("Hello")))));

        #endregion
    }

    static void ReadDocument(string path)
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

    static void ValidateDocument(string path)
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

    static void QueryDocument(string path)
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
