using OfficeOpenXml.Tests;

namespace OfficeOpenXml.Benchmarks;

static class ScenarioFiles
{
    public static byte[] Read(string name)
    {
        using var stream = TestAssets.GetStream(name);
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }

    /// <summary>
    /// A stream that can grow, for a document that is edited.
    /// </summary>
    public static MemoryStream ToEditableStream(byte[] file)
    {
        var stream = new MemoryStream();
        stream.Write(file);
        stream.Position = 0;
        return stream;
    }
}
