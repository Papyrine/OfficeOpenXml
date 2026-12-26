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
        Assert.ThrowsExactly<InvalidOperationException>(() => parent.Remove());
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
        await Assert.That(parent.AddChild(null!, throwOnError: false)).IsFalse();
        await Assert.That(Names(parent)).IsEqualTo("1");

        Assert.ThrowsExactly<ArgumentNullException>(() => parent.ReplaceChild(null!, child));
        Assert.ThrowsExactly<ArgumentNullException>(() => parent.AddChild(null!));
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
        run.RemoveAttribute("unknown", null!);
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

    static Paragraph Create(params string[] names) =>
        new(names.Select(_ => new Run
        {
            RsidRunAddition = _
        }));

    static string Names(OpenXmlElement parent) =>
        string.Join(" ", parent.Elements<Run>().Select(_ => _.RsidRunAddition!.Value));
}
