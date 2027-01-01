using System.Text.RegularExpressions;
using V = OfficeOpenXml.Validation;
using W = OfficeOpenXml.Wordprocessing;

/// <summary>
/// Appends every Word test document to one that has content of each kind, and compares it with what
/// it was on its own.
/// </summary>
/// <remarks>
/// The test documents have errors of their own, which appending keeps. So a check only fails for
/// what the source didn't have.
/// </remarks>
public class AppendEveryDocumentTests
{
    [Test]
    public async Task KeepingTheLook() =>
        await Run(UsualDocument(), new());

    [Test]
    public async Task UsingTheExistingStyles() =>
        await Run(
            UsualDocument(),
            new()
            {
                Styles = WAppendStyles.UseExisting
            });

    /// <summary>
    /// To a document where everything that could come through is set to something else.
    /// </summary>
    [Test]
    public async Task ToAnOddDocument() =>
        await Run(OddDocument(), new());

    /// <summary>
    /// Every name and id in the document is taken then.
    /// </summary>
    [Test]
    public async Task ToItself() =>
        await Run(null, new());

    static async Task Run(byte[]? existing, WAppendOptions options)
    {
        var failures = new ConcurrentBag<string>();
        var count = 0;
        Parallel.ForEach(
            SourceDocuments.Names,
            name =>
            {
                try
                {
                    if (SourceDocuments.TryRead(name) is not { } bytes)
                    {
                        return;
                    }

                    Interlocked.Increment(ref count);
                    foreach (var failure in Check(existing ?? bytes, bytes, options))
                    {
                        failures.Add($"{name}: {failure}");
                    }
                }
                catch (Exception exception)
                {
                    failures.Add($"{name}: {exception}");
                }
            });

        await Assert.That(count).IsGreaterThan(300);
        if (!failures.IsEmpty)
        {
            Assert.Fail(string.Join("\n", failures.OrderBy(_ => _, StringComparer.Ordinal)));
        }
    }

    static byte[] OddDocument()
    {
        using var document = WDocument.Create();
        document.Styles.SetDefaults(
            _ =>
            {
                _.Name = "Comic Sans MS";
                _.Size = 16;
                _.Color = WColor.FromRgb(200, 0, 0);
            });
        var section = document.Body.Section;
        section.PageSetup.Orientation = WPageOrientation.Landscape;
        section.AddHeader(WHeaderFooterKind.First).Paragraph("Existing first header");
        section.AddHeader(WHeaderFooterKind.Even).Paragraph("Existing even header");
        section.AddHeader().Paragraph("Existing header");
        section.AddFooter(WHeaderFooterKind.Even).Paragraph("Existing even footer");
        document.Body.Paragraph("Existing text");
        document.Body.AddSection();
        document.Body.Paragraph("Existing note");
        document.MainPart.AddNewPart<EndnotesPart>().Endnotes = new(
            new W.Endnote(new W.Paragraph(new W.Run(new W.EndnoteReferenceMark(), new W.Text("The note"))))
            {
                Id = 1
            });
        document.Root.Descendants<W.Run>().Last().AppendChild(
            new W.EndnoteReference
            {
                Id = 1
            });
        return document.ToArray();
    }

    static byte[] UsualDocument()
    {
        using var document = WDocument.Create();
        document.Styles.EnsureBuiltIn(WBuiltInStyle.Heading1, WBuiltInStyle.TableGrid, WBuiltInStyle.Caption);
        document.Body.Section.AddHeader().Paragraph("Existing header");
        document.Body.Section.AddFooter().Paragraph("Existing footer");
        document.Body.Paragraph("Existing heading", "Heading1");
        document.Builder.ListItem(document.Numbering.AddNumbered()).Writeln("Existing item");
        document.Body.AddParagraph("Existing note").AddFootnote(document, _ => _.AddParagraph("The note"));
        document.Body.AddParagraph().AddImage(document, SamplePng.Create(10, 10));
        document.Body.AddTable(_ => _.AddRow().AddCell("Existing cell"));
        return document.ToArray();
    }

    static IEnumerable<string> Check(byte[] existing, byte[] source, WAppendOptions options)
    {
        byte[] merged;
        using (var document = WDocument.OpenForAppend(existing))
        {
            using var view = WDocumentView.Open(source);
            document.Append(view, options);
            merged = document.ToArray();
        }

        using var before = WordprocessingDocument.Open(new MemoryStream(source), false);
        using var after = WordprocessingDocument.Open(new MemoryStream(merged), false);
        var from = before.MainDocumentPart!.Document!.Body!;
        var to = after.MainDocumentPart!.Document!.Body!;

        foreach (var error in NewErrors(before, after, existing == source ? 2 : 1))
        {
            yield return error;
        }

        var text = TextOf(from);
        if (!TextOf(to).EndsWith(text, StringComparison.Ordinal))
        {
            yield return "The text is different";
        }

        // Nothing is appended for a document without content, not even its section.
        var hasContent = from.ChildElements.Any(_ => _ is not W.SectionProperties);
        if (hasContent)
        {
            foreach (var difference in PageDifferences(before.MainDocumentPart, after.MainDocumentPart))
            {
                yield return difference;
            }
        }

        using var first = WordprocessingDocument.Open(new MemoryStream(existing), false);
        // Compared by number, because an id that nothing has gets another one too.
        var known = Dangling(before.MainDocumentPart)
            .Concat(Dangling(first.MainDocumentPart!))
            .ToLookup(KindOf);
        foreach (var dangling in Dangling(after.MainDocumentPart).GroupBy(KindOf))
        {
            if (dangling.Count() > known[dangling.Key].Count())
            {
                yield return dangling.Last();
            }
        }

        if (hasContent &&
            options.Styles == WAppendStyles.KeepLook)
        {
            foreach (var difference in Differences(before.MainDocumentPart, after.MainDocumentPart))
            {
                yield return difference;
            }
        }

        foreach (var difference in ExistingDifferences(first.MainDocumentPart!, after.MainDocumentPart))
        {
            yield return difference;
        }
    }

    static IEnumerable<string> ExistingDifferences(MainDocumentPart before, MainDocumentPart after)
    {
        var from = new LookReader(before);
        var to = new LookReader(after);
        var blocks = from.Body();
        var mergedBlocks = to.Body().Take(blocks.Count).ToList();
        // A new page comes after the last paragraph, so the space after it doesn't show.
        var last = from.LastParagraph;
        if (last >= 0 &&
            mergedBlocks.Count == blocks.Count)
        {
            blocks[last] = WithoutSpaceAfter(blocks[last]);
            mergedBlocks[last] = WithoutSpaceAfter(mergedBlocks[last]);
        }

        var was = blocks.Concat(from.Sections()).Concat(from.Pages().OfType<string>()).ToList();
        var isNow = mergedBlocks
            .Concat(to.Sections().Take(from.SectionCount))
            .Concat(to.Pages().Take(from.SectionCount).OfType<string>())
            .ToList();
        if (!was.SequenceEqual(isNow))
        {
            yield return $"The existing content looks different{Describe(was.Zip(isNow))}";
        }
    }

    static string WithoutSpaceAfter(string block) =>
        Regex.Replace(block, @";spacing\.after\w*:[^; \n]*|spacing\.after\w*:[^; \n]*;?", "");

    static IEnumerable<string> PageDifferences(MainDocumentPart before, MainDocumentPart after)
    {
        var pages = new LookReader(before).Pages();
        var mergedPages = new LookReader(after).Pages();
        var text = Describe(
            pages
                .Zip(mergedPages.Skip(mergedPages.Count - pages.Count))
                // Without section properties, the size of the page depends on the computer.
                .Where(_ => _.First != null)
                .Select(_ => (_.First!, _.Second ?? "")));
        if (text != "")
        {
            yield return $"The pages are different{text}";
        }
    }

    static string Describe(IEnumerable<(string First, string Second)> pairs) =>
        string.Concat(
            pairs
                .Where(_ => _.First != _.Second)
                .Take(3)
                .Select(_ => $"\n    was {FirstDifference(_.First, _.Second)}\n    is  {FirstDifference(_.Second, _.First)}"));

    // Only the first few, because one cause usually shows in many places.
    static IEnumerable<string> Differences(MainDocumentPart before, MainDocumentPart after)
    {
        var from = new LookReader(before);
        var to = new LookReader(after);
        var blocks = from.Body();
        var mergedBlocks = to.Body();
        var sections = from.Sections();
        var mergedSections = to.Sections();
        var text = Describe(
            blocks
                .Zip(mergedBlocks.Skip(mergedBlocks.Count - blocks.Count))
                .Concat(sections.Zip(mergedSections.Skip(mergedSections.Count - sections.Count))));
        if (text != "")
        {
            yield return text;
        }
    }

    static string FirstDifference(string text, string other)
    {
        var parts = text.Split(';', '\n');
        var others = other.Split(';', '\n');
        return string.Join(" ; ", parts.Except(others).Take(6));
    }

    static IEnumerable<string> NewErrors(WordprocessingDocument before, WordprocessingDocument after, int times)
    {
        var validator = new V.OpenXmlValidator(FileFormatVersions.Microsoft365)
        {
            MaxNumberOfErrors = 0
        };
        var known = validator
            .Validate(before)
            .GroupBy(Describe)
            .ToDictionary(_ => _.Key, _ => _.Count() * times);
        foreach (var group in validator.Validate(after).GroupBy(Describe))
        {
            _ = known.TryGetValue(group.Key, out var count);
            if (group.Count() > count)
            {
                var error = group.Last();
                yield return $"{group.Count() - count} x {error.Description} {error.Part?.Uri} {error.Path?.XPath}";
            }
        }
    }

    // An element in the wrong place is described by what is before it, which can be new. The others
    // have ids in the text, which change.
    static string Describe(V.ValidationErrorInfo error)
    {
        if (error.RelatedNode is { } related)
        {
            return $"{error.Node?.LocalName} {related.LocalName}";
        }

        return error.Id + error.Node?.LocalName + new string([.. error.Description.Where(_ => !char.IsDigit(_))]);
    }

    static string TextOf(OpenXmlElement body) =>
        string.Concat(body.Descendants<W.Text>().Select(_ => _.Text));

    // What refers to something that isn't there.
    static IEnumerable<string> Dangling(MainDocumentPart main)
    {
        var styles = Values(main.StyleDefinitionsPart?.Styles, (W.Style _) => _.StyleId?.Value);
        var lists = Values(main.NumberingDefinitionsPart?.Numbering, (W.NumberingInstance _) => _.NumberID?.InnerText);
        var footnotes = Values(main.FootnotesPart?.Footnotes, (W.Footnote _) => _.Id?.InnerText);
        var endnotes = Values(main.EndnotesPart?.Endnotes, (W.Endnote _) => _.Id?.InnerText);
        var comments = Values(main.WordprocessingCommentsPart?.Comments, (W.Comment _) => _.Id?.Value);

        OpenXmlPart?[] parts =
        [
            main,
            ..main.HeaderParts,
            ..main.FooterParts,
            main.FootnotesPart,
            main.EndnotesPart,
            main.WordprocessingCommentsPart,
            main.StyleDefinitionsPart,
            main.NumberingDefinitionsPart
        ];
        foreach (var part in parts)
        {
            if (part?.RootElement is not { } root)
            {
                continue;
            }

            foreach (var element in root.Descendants())
            {
                var message = element switch
                {
                    W.ParagraphStyleId style => Missing("style", style.Val, styles),
                    W.RunStyle style => Missing("style", style.Val, styles),
                    W.TableStyle style => Missing("style", style.Val, styles),
                    W.BasedOn style => Missing("style", style.Val, styles),
                    W.ParagraphStyleIdInLevel style => Missing("style", style.Val, styles),
                    W.NumberingId {Val.Value: not 0} list => Missing("list", list.Val, lists),
                    W.FootnoteReference note => Missing("footnote", note.Id, footnotes),
                    W.EndnoteReference note => Missing("endnote", note.Id, endnotes),
                    W.CommentReference comment => Missing("comment", comment.Id, comments),
                    _ => null
                };
                if (message != null)
                {
                    yield return message;
                }

                foreach (var attribute in element.GetAttributes())
                {
                    if (attribute is {NamespaceUri: "http://schemas.openxmlformats.org/officeDocument/2006/relationships", Value: {Length: > 0} id} &&
                        !part.TryGetPartById(id, out _) &&
                        part.ExternalRelationships.All(_ => _.Id != id) &&
                        part.HyperlinkRelationships.All(_ => _.Id != id))
                    {
                        yield return $"No relationship for {element.LocalName}";
                    }
                }
            }
        }
    }

    static string KindOf(string dangling) =>
        dangling.Split(" for ")[0];

    static HashSet<string> Values<T>(OpenXmlElement? root, Func<T, string?> value)
        where T : OpenXmlElement =>
        [.. root?.Elements<T>().Select(value).OfType<string>() ?? []];

    static string? Missing(string kind, OpenXmlSimpleType? value, HashSet<string> values) =>
        value?.InnerText is { } text && !values.Contains(text) ? $"No {kind} for {text}" : null;
}
