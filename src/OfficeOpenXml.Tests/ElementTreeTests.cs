using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests;

/// <summary>
/// Moves elements around in a tree, including the moves that aren't allowed.
/// </summary>
public class ElementTreeTests
{
    [Test]
    public async Task InsertAfter()
    {
        var parent = Create("1", "2");
        var first = parent.FirstChild;
        var last = parent.LastChild;

        parent.InsertAfter(
            new Run
            {
                RsidRunAddition = "middle"
            },
            first);
        parent.InsertAfter(
            new Run
            {
                RsidRunAddition = "end"
            },
            last);
        parent.InsertAfter(
            new Run
            {
                RsidRunAddition = "start"
            },
            null);

        await Assert.That(Names(parent)).IsEqualTo("start 1 middle 2 end");
        await Assert.That(parent.LastChild!.NextSibling()).IsNull();
    }

    [Test]
    public async Task InsertBefore()
    {
        var parent = Create("1", "2");
        var first = parent.FirstChild;
        var last = parent.LastChild;

        parent.InsertBefore(
            new Run
            {
                RsidRunAddition = "start"
            },
            first);
        parent.InsertBefore(
            new Run
            {
                RsidRunAddition = "middle"
            },
            last);
        parent.InsertBefore(
            new Run
            {
                RsidRunAddition = "end"
            },
            null);

        await Assert.That(Names(parent)).IsEqualTo("start 1 middle 2 end");
        await Assert.That(parent.LastChild!.NextSibling()).IsNull();
    }

    [Test]
    public async Task InsertAt()
    {
        var parent = Create("1", "2");

        parent.InsertAt(
            new Run
            {
                RsidRunAddition = "start"
            },
            0);
        parent.InsertAt(
            new Run
            {
                RsidRunAddition = "middle"
            },
            2);
        parent.InsertAt(
            new Run
            {
                RsidRunAddition = "end"
            },
            4);

        await Assert.That(Names(parent)).IsEqualTo("start 1 middle 2 end");

        Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => parent.InsertAt(new Run(), -1));
        Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => parent.InsertAt(new Run(), 6));
    }

    [Test]
    public async Task InsertBesideSelf()
    {
        var parent = Create("1");
        var child = parent.FirstChild!;

        child.InsertBeforeSelf(new Run
        {
            RsidRunAddition = "start"
        });
        child.InsertAfterSelf(new Run
        {
            RsidRunAddition = "end"
        });

        await Assert.That(Names(parent)).IsEqualTo("start 1 end");

        Assert.ThrowsExactly<InvalidOperationException>(() => parent.InsertBeforeSelf(new Paragraph()));
        Assert.ThrowsExactly<InvalidOperationException>(() => parent.InsertAfterSelf(new Paragraph()));
    }

    [Test]
    public async Task ReplaceChild()
    {
        var parent = Create("1", "2", "3");

        foreach (var child in parent.ChildElements.ToList())
        {
            var replaced = parent.ReplaceChild(
                new Run
                {
                    RsidRunAddition = $"new{((Run)child).RsidRunAddition}"
                },
                child);

            await Assert.That(replaced).IsSameReferenceAs(child);
            await Assert.That(child.Parent).IsNull();
        }

        await Assert.That(Names(parent)).IsEqualTo("new1 new2 new3");
    }

    [Arguments(0, "2 3")]
    [Arguments(1, "1 3")]
    [Arguments(2, "1 2")]
    [Test]
    public async Task RemoveChild(int index, string expected)
    {
        var parent = Create("1", "2", "3");
        var child = parent.ChildElements[index];

        await Assert.That(parent.RemoveChild(child)).IsSameReferenceAs(child);

        await Assert.That(Names(parent)).IsEqualTo(expected);
        await Assert.That(child.Parent).IsNull();
        await Assert.That(child.NextSibling()).IsNull();

        // It can be used again
        parent.AppendChild(child);
        await Assert.That(parent.LastChild).IsSameReferenceAs(child);
    }

    [Test]
    public async Task RemoveOnlyChild()
    {
        var parent = Create("1");

        parent.FirstChild!.Remove();

        await Assert.That(parent.HasChildren).IsFalse();
        await Assert.That(parent.LastChild).IsNull();
        Assert.ThrowsExactly<InvalidOperationException>(parent.Remove);
    }

    [Test]
    public async Task RemoveAllChildrenOfType()
    {
        var parent = Create("1", "2");
        parent.PrependChild(new ParagraphProperties());
        parent.InsertAt(new Hyperlink(), 2);

        parent.RemoveAllChildren<Run>();

        await Assert.That(parent.ChildElements.Select(_ => _.LocalName)).IsEquivalentTo(["pPr", "hyperlink"]);
    }

    // R is a run, which is removed, and h a hyperlink, which isn't
    [Arguments("")]
    [Arguments("h")]
    [Arguments("R")]
    [Arguments("RRR")]
    [Arguments("Rh")]
    [Arguments("hR")]
    [Arguments("hRh")]
    [Arguments("RhR")]
    [Arguments("RRhhRR")]
    [Arguments("hhRRhRhhR")]
    [Test]
    public async Task RemoveAllChildrenOfTypeAnywhere(string kinds)
    {
        var parent = new Paragraph(kinds.Select(_ => _ == 'R' ? (OpenXmlElement) new Run() : new Hyperlink()));
        var removed = parent.Elements<Run>().ToList();
        List<OpenXmlElement> kept = [.. parent.Elements<Hyperlink>()];

        parent.RemoveAllChildren<Run>();

        await Assert.That(parent.ChildElements).IsEquivalentTo(kept, CollectionOrdering.Matching);
        await Assert.That(parent.LastChild).IsSameReferenceAs(kept.LastOrDefault());
        await Assert.That(removed.All(_ => _.Parent is null && _.NextSibling() is null)).IsTrue();

        // The last child still leads back to the first, so more can be added
        var added = new Run();
        parent.AppendChild(added);
        kept.Add(added);
        await Assert.That(parent.ChildElements).IsEquivalentTo(kept, CollectionOrdering.Matching);
    }

    /// <summary>
    /// Removing several children remembers the one before each, which something that handles the events can remove too.
    /// </summary>
    [Test]
    public async Task RemoveAllChildrenOfTypeWhileOthersAreRemoved()
    {
        using var document = WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
        var before = new Hyperlink();
        var parent = new Paragraph(new Hyperlink(), before, new Run(), new Hyperlink(), new Run());
        var root = new Document(new Body(parent));
        document.AddMainDocumentPart().Document = root;
        var removed = 0;

        root.OpenXmlElementContext!.ElementRemoving += (_, eventArgs) =>
        {
            if (eventArgs.Element is Run && before.Parent is not null)
            {
                before.Remove();
            }
        };
        root.OpenXmlElementContext.ElementRemoved += (_, _) => removed++;

        parent.RemoveAllChildren<Run>();

        await Assert.That(parent.ChildElements.Select(_ => _.LocalName)).IsEquivalentTo(["hyperlink", "hyperlink"], CollectionOrdering.Matching);
        await Assert.That(parent.LastChild!.NextSibling()).IsNull();
        await Assert.That(removed).IsEqualTo(3);
    }

    [Test]
    public async Task PreviousSiblingOfType()
    {
        var parent = Create("1", "2", "3");
        var runs = parent.Elements<Run>().ToList();
        parent.InsertBefore(new Hyperlink(), runs[2]);

        await Assert.That(runs[0].PreviousSibling<Run>()).IsNull();
        await Assert.That(runs[1].PreviousSibling<Run>()).IsSameReferenceAs(runs[0]);
        // The nearest one, past an element of another type
        await Assert.That(runs[2].PreviousSibling<Run>()).IsSameReferenceAs(runs[1]);
        await Assert.That(runs[2].PreviousSibling<OpenXmlElement>()).IsSameReferenceAs(runs[2].PreviousSibling());
        // Neither the element itself nor one after it
        await Assert.That(runs[1].PreviousSibling<Hyperlink>()).IsNull();
        await Assert.That(parent.PreviousSibling<Paragraph>()).IsNull();
    }

    /// <summary>
    /// A removed element no longer knows what came after it, so a loop over its siblings ends there.
    /// </summary>
    [Test]
    public async Task ElementsEndAtAnElementThatIsRemoved()
    {
        var parent = Create("1", "2", "3");
        var read = new List<string>();

        foreach (var run in parent.Elements<Run>())
        {
            read.Add(run.RsidRunAddition!.Value!);

            if (read.Count == 2)
            {
                run.Remove();
            }
        }

        await Assert.That(read).IsEquivalentTo(["1", "2"], CollectionOrdering.Matching);
        await Assert.That(Names(parent)).IsEqualTo("1 3");
    }

    /// <summary>
    /// A loop over descendants goes on after the parent of an element that is removed, and through its own descendants.
    /// </summary>
    [Test]
    public async Task DescendantsGoOnAfterAnElementThatIsRemoved()
    {
        var body = new Body(Create("1", "2"), new Paragraph(new Hyperlink(new Run
        {
            RsidRunAddition = "3"
        })), Create("4"));
        var read = new List<string>();

        foreach (var element in body.Descendants())
        {
            if (element is Run run)
            {
                read.Add(run.RsidRunAddition!.Value!);
            }

            if (element is Hyperlink or Run { RsidRunAddition.Value: "1" })
            {
                element.Remove();
            }
        }

        await Assert.That(read).IsEquivalentTo(["1", "3", "4"], CollectionOrdering.Matching);
        await Assert.That(body.Descendants<Run>().Select(_ => _.RsidRunAddition!.Value!)).IsEquivalentTo(["2", "4"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task NothingHappensWithoutAnElement()
    {
        var parent = Create("1");
        var child = parent.FirstChild;

        await Assert.That(parent.AppendChild<Run>(null)).IsNull();
        await Assert.That(parent.PrependChild<Run>(null)).IsNull();
        await Assert.That(parent.InsertAt<Run>(null, 0)).IsNull();
        await Assert.That(parent.InsertAfter<Run>(null, child)).IsNull();
        await Assert.That(parent.InsertBefore<Run>(null, child)).IsNull();
        await Assert.That(parent.RemoveChild<Run>(null)).IsNull();
        await Assert.That(parent.ReplaceChild<Run>(new Run(), null)).IsNull();
        await Assert.That(parent.AddChild(null, throwOnError: false)).IsFalse();
        await Assert.That(Names(parent)).IsEqualTo("1");

        Assert.ThrowsExactly<ArgumentNullException>(() => parent.AddChild(null));
    }

    [Test]
    public async Task ElementsInAnotherTreeCannotBeInserted()
    {
        var parent = Create("1");
        var child = parent.FirstChild;
        var used = Create("used").FirstChild!;

        Assert.ThrowsExactly<InvalidOperationException>(() => parent.AppendChild(used));
        Assert.ThrowsExactly<InvalidOperationException>(() => parent.PrependChild(used));
        Assert.ThrowsExactly<InvalidOperationException>(() => parent.InsertAt(used, 0));
        Assert.ThrowsExactly<InvalidOperationException>(() => parent.InsertAfter(used, child));
        Assert.ThrowsExactly<InvalidOperationException>(() => parent.InsertBefore(used, child));
        Assert.ThrowsExactly<InvalidOperationException>(() => parent.ReplaceChild(used, child));

        await Assert.That(Names(parent)).IsEqualTo("1");
    }

    [Test]
    public async Task OtherElementMustBeAChild()
    {
        var parent = Create("1");
        var other = Create("other").FirstChild!;

        Assert.ThrowsExactly<InvalidOperationException>(() => parent.InsertAfter(new Run(), other));
        Assert.ThrowsExactly<InvalidOperationException>(() => parent.InsertBefore(new Run(), other));
        Assert.ThrowsExactly<InvalidOperationException>(() => parent.ReplaceChild(new Run(), other));
        Assert.ThrowsExactly<InvalidOperationException>(() => parent.RemoveChild(other));

        await Assert.That(Names(parent)).IsEqualTo("1");
        await Assert.That(other.Parent).IsNotNull();
    }

    [Test]
    public async Task LeafElementsHaveNoChildren()
    {
        var leaf = new Bold();

        Assert.ThrowsExactly<InvalidOperationException>(() => leaf.AppendChild(new Run()));
        Assert.ThrowsExactly<InvalidOperationException>(() => leaf.PrependChild(new Run()));
        Assert.ThrowsExactly<InvalidOperationException>(() => leaf.InsertAt(new Run(), 0));
        Assert.ThrowsExactly<InvalidOperationException>(() => leaf.InsertAfter(new Run(), null));
        Assert.ThrowsExactly<InvalidOperationException>(() => leaf.InsertBefore(new Run(), null));
        Assert.ThrowsExactly<InvalidOperationException>(() => leaf.RemoveChild(new Run()));
        Assert.ThrowsExactly<InvalidOperationException>(() => leaf.ReplaceChild(new Run(), new Run()));

        await Assert.That(leaf.HasChildren).IsFalse();
        await Assert.That(leaf.LastChild).IsNull();
    }

    [Test]
    public async Task AddChildPutsElementsInSchemaOrder()
    {
        var properties = new RunProperties();

        properties.AddChild(new FontSize
        {
            Val = "24"
        });
        properties.AddChild(new Bold());
        properties.AddChild(new RunFonts());

        // Replaces the one that is already there
        properties.AddChild(new FontSize
        {
            Val = "36"
        });

        await Assert.That(properties.ChildElements.Select(_ => _.LocalName)).IsEquivalentTo(["rFonts", "b", "sz"]);
        await Assert.That(properties.FontSize!.Val!.Value).IsEqualTo("36");

        await Assert.That(properties.AddChild(new Paragraph(), throwOnError: false)).IsFalse();
        Assert.ThrowsExactly<InvalidOperationException>(() => properties.AddChild(new Paragraph()));
        await Assert.That(properties.ChildElements.Count).IsEqualTo(3);
    }

    [Test]
    public async Task Attributes()
    {
        var run = new Run
        {
            RsidRunAddition = "1"
        };
        run.SetAttribute(new("x", "other", "urn:x", "2"));

        await Assert.That(run.GetAttribute("other", "urn:x").Value).IsEqualTo("2");

        run.SetAttribute(new("x", "other", "urn:x", "3"));
        await Assert.That(run.ExtendedAttributes.Select(_ => _.Value!)).IsEquivalentTo(["3"]);

        // Names that aren't there are ignored
        run.RemoveAttribute("unknown", "urn:x");
        run.RemoveAttribute("unknown", null);
        await Assert.That(run.GetAttributes().Count).IsEqualTo(2);

        run.RemoveAttribute("other", "urn:x");
        run.RemoveAttribute("rsidR", run.NamespaceUri);
        await Assert.That(run.HasAttributes).IsFalse();
        await Assert.That(run.RsidRunAddition).IsNull();

        Assert.ThrowsExactly<KeyNotFoundException>(() => run.GetAttribute("other", "urn:x"));
        Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => run.GetAttribute("", "urn:x"));
        Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => run.RemoveAttribute("", "urn:x"));
        Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => run.SetAttribute(default));
        Assert.ThrowsExactly<InvalidOperationException>(() => run.SetAttribute(new("xmlns", "x", "http://www.w3.org/2000/xmlns/", "urn:x")));
    }

    [Test]
    public async Task NamespaceDeclarations()
    {
        var run = new Run();
        run.AddNamespaceDeclaration("x", "urn:x");

        await Assert.That(run.LookupNamespace("x")).IsEqualTo("urn:x");
        await Assert.That(run.LookupPrefix("urn:x")).IsEqualTo("x");

        Assert.ThrowsExactly<InvalidOperationException>(() => run.AddNamespaceDeclaration("x", "urn:y"));
        Assert.ThrowsExactly<ArgumentNullException>(() => run.AddNamespaceDeclaration("", "urn:y"));
        Assert.ThrowsExactly<ArgumentNullException>(() => run.AddNamespaceDeclaration("y", ""));
        Assert.ThrowsExactly<ArgumentNullException>(() => run.RemoveNamespaceDeclaration(""));

        run.RemoveNamespaceDeclaration("x");
        await Assert.That(run.LookupNamespace("x")).IsNull();
        await Assert.That(run.LookupPrefix("urn:x")).IsNull();
    }

    [Test]
    public async Task InnerTextIsThatOfEveryDescendant()
    {
        // Text next to elements isn't part of it, except in an element that the library doesn't know
        var paragraph = new Paragraph(
            """
            <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:o="urn:other">
              <w:pPr><w:keepNext/></w:pPr>
              <w:r><w:rPr><w:b/></w:rPr><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r>
              <o:text>c</o:text>
              <o:nested><o:text>d</o:text><o:empty/><o:text>e</o:text></o:nested>
              <w:hyperlink><w:r><w:t>f</w:t></w:r></w:hyperlink>
            </w:p>
            """);

        await Assert.That(paragraph.InnerText).IsEqualTo("abcdef");
        await Assert.That(paragraph.CloneNode(true).InnerText).IsEqualTo("abcdef");
        await Assert.That(new Paragraph(new Run(), new Run(new Text(""))).InnerText).IsEqualTo("");
    }

    /// <summary>
    /// An element only knows the one after it, so finding the one before it uses what earlier searches found. Changes
    /// between the searches must not make that wrong.
    /// </summary>
    [Test]
    [Arguments(1)]
    [Arguments(2)]
    [Arguments(3)]
    [Arguments(4)]
    public async Task ChangesBetweenSearches(int seed)
    {
        var random = new Random(seed);
        var expected = Enumerable.Range(0, 100).Select(_ => (OpenXmlElement) new Run()).ToList();
        var parent = new Paragraph(expected);
        var other = new Paragraph(Enumerable.Range(0, 100).Select(_ => new Run()));

        // Mostly beside the last one, as a loop over the children does
        var position = 0;

        for (var i = 0; i < 5000; i++)
        {
            position = random.Next(20) == 0 ? random.Next(expected.Count) : position + random.Next(3) - 1;
            position = System.Math.Min(System.Math.Max(position, 0), expected.Count - 1);
            var element = expected[position];
            var before = position == 0 ? null : expected[position - 1];

            switch (random.Next(expected.Count < 50 ? 6 : 9))
            {
                case 0:
                case 1:
                case 2:
                    await Assert.That(ReferenceEquals(element.PreviousSibling(), before)).IsTrue();
                    break;
                case 3:
                    expected.Insert(position, parent.InsertBefore(new Run(), element)!);
                    break;
                case 4:
                    var added = new Run();
                    parent.ReplaceChild(added, element);
                    expected[position] = added;
                    await Assert.That(element.Parent).IsNull();
                    break;
                case 5:
                    await Assert.That(ReferenceEquals(parent.ChildElements[position], element)).IsTrue();
                    break;
                case 6:
                case 7:
                    element.Remove();
                    expected.RemoveAt(position);
                    await Assert.That(element.NextSibling()).IsNull();
                    break;
                default:
                    // The one that was found last can be in another parent now, and come back in another place
                    element.Remove();
                    other.InsertAt(element, 50);
                    await Assert.That(element.PreviousSibling()!.Parent).IsSameReferenceAs(other);
                    element.Remove();
                    parent.PrependChild(element);
                    expected.RemoveAt(position);
                    expected.Insert(0, element);
                    break;
            }
        }

        await Assert.That(parent.ChildElements).IsEquivalentTo(expected, CollectionOrdering.Matching);
        await Assert.That(parent.LastChild).IsSameReferenceAs(expected[^1]);

        // Backwards
        var current = parent.LastChild;
        for (var i = expected.Count - 1; i >= 0; i--)
        {
            await Assert.That(ReferenceEquals(current, expected[i])).IsTrue();
            current = current!.PreviousSibling();
        }

        await Assert.That(current).IsNull();
    }

    [Test]
    public async Task CloneHasItsOwnValues()
    {
        var paragraph = new Paragraph(
            """
            <w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:o="urn:other" w:rsidR="00A11111" w:rsidP="00B22222" o:own="1">
              <w:pPr><w:ind w:left="10"/></w:pPr><w:r><w:t xml:space="preserve"> a </w:t></w:r><o:text o:name="b">c</o:text>
            </w:p>
            """);

        // One has a value that was read, and the other still has its text
        await Assert.That(paragraph.RsidParagraphAddition!.Value).IsEqualTo("00A11111");
        var xml = paragraph.OuterXml;
        var clone = (Paragraph) paragraph.CloneNode(true);
        await Assert.That(clone.OuterXml).IsEqualTo(xml);
        await Assert.That(clone.Parent).IsNull();

        clone.RsidParagraphAddition!.Value = "00C33333";
        clone.RsidParagraphProperties!.Value = "00D44444";
        clone.ParagraphProperties!.Indentation!.Left = "20";
        clone.LastChild!.Remove();

        await Assert.That(paragraph.OuterXml).IsEqualTo(xml);
        await Assert.That(clone.OuterXml).Contains("00C33333").And.Contains("00D44444").And.Contains("w:left=\"20\"");

        await Assert.That(paragraph.CloneNode(false).HasChildren).IsFalse();
        await Assert.That(paragraph.CloneNode(false).GetAttributes()).IsEquivalentTo(paragraph.GetAttributes(), CollectionOrdering.Matching);
    }

    static Paragraph Create(params string[] names) =>
        new(names.Select(_ => new Run
        {
            RsidRunAddition = _
        }));

    static string Names(OpenXmlElement parent) =>
        string.Join(' ', parent.Elements<Run>().Select(_ => _.RsidRunAddition!.Value));
}
