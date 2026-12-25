using System.Collections.Concurrent;
using OfficeOpenXml.Packaging;
using static OfficeOpenXml.Tests.TestAssets;

namespace OfficeOpenXml.Tests;

/// <summary>
/// Opens every test document and reads all of it: the root element of each part, every element below it, and every
/// property that holds the value of an attribute. The snapshot lists what couldn't be read, so it shows when a change
/// makes more or less of the documents readable. A new test document changes it too.
/// </summary>
public class EveryDocumentTests
{
    const int documentsShown = 4;
    const int textsShown = 6;
    const int textLength = 80;

    static readonly ConcurrentDictionary<Type, PropertyInfo[]> valueProperties = new();

    [Test]
    public async Task ReadEverything()
    {
        var names = GetNames().Where(_ => Opener(_) is not null).ToList();
        var result = new Result();

        Parallel.ForEach(names, _ => ReadDocument(_, result));

        // Reading a document must leave its file as it was
        await Assert.That(result.Changed).IsEmpty();
        await Verify(result.Report(names.Count));
    }

    static void ReadDocument(string name, Result result)
    {
        var bytes = Bytes(name);

        // A copy, so that a bug that writes to it can't change the test documents
        var path = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid()}{Path.GetExtension(name)}");
        File.WriteAllBytes(path, bytes);

        try
        {
            try
            {
                using var package = Opener(name)(path);
                result.Opened();

                // Not as an extension method, which would be the one of TestPackageExtensions here
                foreach (var part in OpenXmlPackageExtensions.GetAllParts(package))
                {
                    try
                    {
                        ReadPart(part, name, result);
                    }
                    catch (Exception exception)
                    {
                        result.Failed($"{name} {part.Uri}", exception);
                    }
                }
            }
            catch (Exception exception)
            {
                result.Failed(name, exception);
            }

            if (!File.ReadAllBytes(path).AsSpan().SequenceEqual(bytes))
            {
                result.Changed.Add(name);
            }
        }
        finally
        {
            // Throws when the document still has the file open
            File.Delete(path);
        }
    }

    static void ReadPart(OpenXmlPart part, string name, Result result)
    {
        if (part.RootElement is not { } root)
        {
            return;
        }

        foreach (var element in root.Descendants().Prepend(root))
        {
            if (element is OpenXmlUnknownElement)
            {
                // What is inside an unknown element is unknown too
                if (element.Parent is not OpenXmlUnknownElement)
                {
                    result.UnknownElements.Add($"{Describe(element)} in {Describe(element.Parent)}", name);
                }

                continue;
            }

            // A class without children keeps the ones it was read with, but they can't be reached and cloning drops them
            if (element is OpenXmlLeafElement {ShadowElement: { } shadow} &&
                shadow.ChildElements.Any(_ => _ is not OpenXmlMiscNode))
            {
                result.LeavesWithChildren.Add(Describe(element), name);
            }

            if (!element.HasAttributes)
            {
                continue;
            }

            var type = element.GetType();

            foreach (var property in valueProperties.GetOrAdd(type, ValueProperties))
            {
                if (property.GetValue(element) is OpenXmlSimpleType {HasValue: false, InnerText: {Length: > 0} text})
                {
                    result.TextWithoutValue.Add($"{type.FullName}.{property.Name} ({NameOf(property.PropertyType)})", name, text);
                }
            }
        }
    }

    static PropertyInfo[] ValueProperties(Type type) =>
    [
        .. type
            .GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(_ => typeof(OpenXmlSimpleType).IsAssignableFrom(_.PropertyType) &&
                        _.GetIndexParameters().Length == 0)
    ];

    static Func<string, OpenXmlPackage> Opener(string name) =>
        Path.GetExtension(name).ToLowerInvariant() switch
        {
            ".docx" or ".docm" or ".dotx" or ".dotm" => _ => WordprocessingDocument.Open(_, false),
            ".xlsx" or ".xlsm" or ".xltx" or ".xltm" => _ => SpreadsheetDocument.Open(_, false),
            ".pptx" or ".pptm" or ".potx" or ".potm" or ".ppsx" or ".ppsm" or ".ppam" => _ => PresentationDocument.Open(_, false),
            _ => null,
        };

    static byte[] Bytes(string name)
    {
        using var stream = GetStream(name);
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        return memory.ToArray();
    }

    static string Describe(OpenXmlElement element) =>
        element switch
        {
            null => "nothing",
            OpenXmlUnknownElement => $"<{element.Prefix}:{element.LocalName}> of {element.NamespaceUri}",
            _ => $"<{element.Prefix}:{element.LocalName}> {element.GetType().FullName}",
        };

    static string NameOf(Type type) =>
        type.IsGenericType
            ? $"{type.Name.Split('`')[0]}<{string.Join(", ", type.GetGenericArguments().Select(NameOf))}>"
            : type.Name;

    class Result
    {
        readonly SortedSet<string> failures = new(StringComparer.Ordinal);
        int opened;

        public ConcurrentBag<string> Changed { get; } = [];

        public Findings TextWithoutValue { get; } = new();

        public Findings UnknownElements { get; } = new();

        public Findings LeavesWithChildren { get; } = new();

        public void Opened() => Interlocked.Increment(ref opened);

        public void Failed(string what, Exception exception)
        {
            lock (failures)
            {
                failures.Add($"{what}: {exception.GetType().Name}");
            }
        }

        public string Report(int documents)
        {
            var builder = new StringBuilder();
            builder.AppendLine($"{documents} documents, of which {opened} open");
            builder.AppendLine();
            builder.AppendLine($"# Documents and parts that throw: {failures.Count}");
            builder.AppendLine();

            foreach (var failure in failures)
            {
                builder.AppendLine(failure);
            }

            TextWithoutValue.Report(builder, "Attributes with text that isn't a value");
            UnknownElements.Report(builder, "Elements without a class");
            LeavesWithChildren.Report(builder, "Elements with children that their class doesn't have");
            return builder.ToString();
        }
    }

    class Findings
    {
        readonly SortedDictionary<string, Finding> kinds = new(StringComparer.Ordinal);

        public void Add(string kind, string document, string text = null)
        {
            lock (kinds)
            {
                if (!kinds.TryGetValue(kind, out var finding))
                {
                    kinds[kind] = finding = new();
                }

                finding.Count++;
                finding.Documents.Add(document);

                if (text is null)
                {
                    return;
                }

                // Keeps the first ones by ordinal, so that the order in which documents are read doesn't matter
                finding.Texts.Add(text.Length > textLength ? text.Substring(0, textLength) : text);

                if (finding.Texts.Count > textsShown)
                {
                    finding.Texts.Remove(finding.Texts.Max);
                }
            }
        }

        public void Report(StringBuilder builder, string title)
        {
            builder.AppendLine();
            builder.AppendLine($"# {title}: {kinds.Count}");

            foreach (var kind in kinds)
            {
                var finding = kind.Value;
                var documents = finding.Documents;
                builder.AppendLine();
                builder.AppendLine(kind.Key);

                if (finding.Texts.Count > 0)
                {
                    builder.AppendLine($"  text: {string.Join(" | ", finding.Texts)}");
                }

                builder.AppendLine($"  {finding.Count} in {documents.Count} {(documents.Count == 1 ? "document" : "documents")}:");

                foreach (var document in documents.Take(documentsShown))
                {
                    builder.AppendLine($"    {document}");
                }

                if (documents.Count > documentsShown)
                {
                    builder.AppendLine($"    and {documents.Count - documentsShown} more");
                }
            }
        }
    }

    class Finding
    {
        public int Count { get; set; }

        public SortedSet<string> Documents { get; } = new(StringComparer.Ordinal);

        public SortedSet<string> Texts { get; } = new(StringComparer.Ordinal);
    }
}
