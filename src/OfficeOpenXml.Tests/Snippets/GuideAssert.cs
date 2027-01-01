namespace Snippets;

/// <summary>
/// What the tests of the how-to guides share.
/// </summary>
static class GuideAssert
{
    /// <summary>
    /// Checks the document as it is in memory, and again after saving and opening it.
    /// </summary>
    public static async Task IsValid<TPackage>(TPackage package)
        where TPackage : OpenXmlPackage
    {
        await Assert.That(Errors(package)).IsEmpty();

        using var stream = new MemoryStream();
        using var copy = package.Clone(stream);
        await Assert.That(Errors(copy)).IsEmpty();
    }

    static string Errors(OpenXmlPackage package)
    {
        var errors = new OpenXmlValidator(FileFormatVersions.Microsoft365)
            .Validate(package)
            .Select(_ => $"{_.Part?.Uri} {_.Path?.XPath}: {_.Description}");
        return string.Join(Environment.NewLine, errors);
    }
}
