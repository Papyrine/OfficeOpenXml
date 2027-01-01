/// <summary>
/// The Word documents among the test documents.
/// </summary>
static class SourceDocuments
{
    public static List<string> Names { get; } =
    [
        .. GetNames()
            .Where(_ => Path.GetExtension(_).ToLowerInvariant() is ".docx" or ".docm" or ".dotx" or ".dotm")
            .OrderBy(_ => _, StringComparer.Ordinal)
    ];

    /// <summary>
    /// The bytes of a document, or null for one that can't be read. Some are broken on purpose.
    /// </summary>
    public static byte[]? TryRead(string name)
    {
        using var stream = GetStream(name);
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        var bytes = memory.ToArray();
        try
        {
            using var package = WordprocessingDocument.Open(new MemoryStream(bytes), false);
            if (package.MainDocumentPart?.Document?.Body == null)
            {
                return null;
            }

            foreach (var part in package.GetAllParts())
            {
                _ = part.RootElement;
            }

            return bytes;
        }
        catch
        {
            return null;
        }
    }
}
