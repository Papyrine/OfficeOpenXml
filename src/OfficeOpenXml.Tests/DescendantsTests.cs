using W = OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests;

/// <summary>
/// The order that <see cref="OpenXmlElement.Descendants()"/> gives elements in, and what it gives when the caller changes
/// them on the way, as with <c>foreach (var run in body.Descendants&lt;Run&gt;()) run.Remove()</c>.
/// </summary>
public class DescendantsTests
{
    [Test]
    public async Task InDocumentOrder()
    {
        var body = Tree();

        await Assert.That(Names(body.Descendants())).IsEqualTo("p1 r1 t1 t2 r2 t3 p2 p3 r3 t4");
        await Assert.That(Names(body.Descendants<W.Text>())).IsEqualTo("t1 t2 t3 t4");
        await Assert.That(Names(body.Descendants<OpenXmlLeafTextElement>())).IsEqualTo("t1 t2 t3 t4");
        await Assert.That(Names(body.Descendants<W.Table>())).IsEmpty();
    }

    [Test]
    public async Task OnlyBelowTheElement()
    {
        var body = Tree();

        await Assert.That(Names(Find(body, "p1").Descendants())).IsEqualTo("r1 t1 t2 r2 t3");
        await Assert.That(Names(Find(body, "r1").Descendants())).IsEqualTo("t1 t2");
        await Assert.That(Names(Find(body, "p2").Descendants())).IsEmpty();
        await Assert.That(Names(Find(body, "t1").Descendants())).IsEmpty();
    }

    [Test]
    public async Task DeeperThanItMakesRoomForAtFirst()
    {
        var root = new W.SdtBlock();
        OpenXmlElement deepest = root;
        for (var depth = 0; depth < 100; depth++)
        {
            deepest.AppendChild(new W.BookmarkStart());
            deepest = deepest.AppendChild(new W.SdtBlock());
            deepest.Parent!.AppendChild(new W.BookmarkEnd());
        }

        var expected = Enumerable.Repeat("bookmarkStart sdt", 100).Concat(Enumerable.Repeat("bookmarkEnd", 100));

        await Assert.That(string.Join(" ", root.Descendants().Select(_ => _.LocalName))).IsEqualTo(string.Join(" ", expected));
    }

    [Test]
    public async Task NothingIsReadBeforeTheFirstElementIsAskedFor()
    {
        var body = Tree();
        var all = body.Descendants();
        var texts = body.Descendants<W.Text>();

        Find(body, "p1").Remove();

        await Assert.That(Names(all)).IsEqualTo("p2 p3 r3 t4");
        await Assert.That(Names(texts)).IsEqualTo("t4");
    }

    [Test]
    public async Task CanBeEnumeratedAgain()
    {
        var body = Tree();
        var all = body.Descendants();
        var expected = Names(all);

        await Assert.That(Names(all)).IsEqualTo(expected);

        // And both at once, which have to keep apart where they are
        using var first = all.GetEnumerator();
        using var second = all.GetEnumerator();
        first.MoveNext();
        first.MoveNext();
        second.MoveNext();

        await Assert.That($"{Name(first.Current)} {Name(second.Current)}").IsEqualTo("r1 p1");
    }

    // An element that is removed has no next sibling anymore. So it goes on with what comes after the parent, and leaves
    // out the siblings that are left.
    [Test]
    public async Task AfterRemovingTheElement_GoesOnAfterItsParent()
    {
        var body = Tree();

        await Assert.That(Walk(body.Descendants(), _ => _ == "r1", _ => _.Remove())).IsEqualTo("p1 r1 t1 t2 p2 p3 r3 t4");
        await Assert.That(Names(body.Descendants())).IsEqualTo("p1 r2 t3 p2 p3 r3 t4");
    }

    [Test]
    public async Task AfterRemovingAnElementAboveIt_GoesOnBelowThat()
    {
        var body = Tree();

        await Assert.That(Walk(body.Descendants(), _ => _ == "t1", _ => _.Parent!.Parent!.Remove())).IsEqualTo("p1 r1 t1 t2 r2 t3");
    }

    [Test]
    public async Task AfterRemovingAll_OnlyTheFirstOfEachParentIsGiven()
    {
        var body = Tree();

        await Assert.That(Walk(body.Descendants<W.Text>(), _ => true, _ => _.Remove())).IsEqualTo("t1 t3 t4");
    }

    [Test]
    public async Task WhatIsAddedAfterTheElement_IsGiven()
    {
        var body = Tree();

        await Assert.That(Walk(
                body.Descendants(),
                _ => _ == "r2",
                _ =>
                {
                    _.AppendChild(new W.Text("in"));
                    _.InsertAfterSelf(new W.Run(new W.Text("after")));
                    _.InsertBeforeSelf(new W.Run(new W.Text("before")));
                }))
            .IsEqualTo("p1 r1 t1 t2 r2 t3 in r after p2 p3 r3 t4");
    }

    [Test]
    public async Task AnElementThatIsMoved_IsGoneOnFromWhereItIs()
    {
        var body = Tree();

        await Assert.That(Walk(
                body.Descendants(),
                _ => _ == "r1",
                _ =>
                {
                    _.Remove();
                    Find(body, "p3").PrependChild(_);
                }))
            .IsEqualTo("p1 r1 t1 t2 r3 t4 p2 p3 r1 t1 t2 r3 t4");
    }

    // Random trees, changed at random while they are walked. Each walk has its own copy of a tree, and the same changes are
    // made to it.
    [Test]
    public async Task ChangedAtRandom_GivesTheSameAsWithAStack()
    {
        var different = new List<string>();
        for (var seed = 0; seed < 3000; seed++)
        {
            var expected = Changed(seed, WithStack);
            var actual = Changed(seed, _ => _.Descendants());
            var typed = Changed(seed, _ => _.Descendants<OpenXmlElement>());
            if (actual != expected || typed != expected)
            {
                different.Add($"{seed}: {expected}, not {actual} and {typed}");
            }
        }

        await Assert.That(different).IsEmpty();
    }

    // What Descendants did when it kept every element on a stack, and not only those with children
    static IEnumerable<OpenXmlElement> WithStack(OpenXmlElement element)
    {
        if (element.FirstChild is not { } last)
        {
            yield break;
        }

        yield return last;

        var stack = new Stack<OpenXmlElement>();
        stack.Push(last);

        while (stack.Count > 0)
        {
            var top = stack.Peek();
            if (top == last && top.FirstChild is { } child)
            {
                last = child;
                stack.Push(last);
                yield return last;
                continue;
            }

            var next = top.NextSibling();
            stack.Pop();
            if (next is not null)
            {
                last = next;
                stack.Push(last);
                yield return last;
            }
        }
    }

    static string Changed(int seed, Func<OpenXmlElement, IEnumerable<OpenXmlElement>> walk)
    {
        var random = new Random(seed);
        var count = 0;
        var root = Numbered(new());
        List<OpenXmlElement> all = [root];
        for (var size = random.Next(1, 40); size > 0; size--)
        {
            var element = Numbered(new());
            all[random.Next(all.Count)].AppendChild(element);
            all.Add(element);
        }

        var given = new StringBuilder();
        foreach (var element in walk(root))
        {
            given.Append(element.GetAttribute("n", "").Value).Append(' ');

            // It would go on for ever where a change puts elements ahead of it each time
            if (given.Length > 2000)
            {
                break;
            }

            var other = all[random.Next(all.Count)];
            switch (random.Next(8))
            {
                case 0 when element.Parent is not null:
                    element.Remove();
                    break;
                case 1 when element.Parent is { } parent && parent != root && parent.Parent is not null:
                    parent.Remove();
                    break;
                case 2:
                    Add(element);
                    break;
                case 3:
                    Add(other);
                    break;
                case 4 when other != root && other.Parent is not null:
                    other.Remove();
                    break;

                // To somewhere that isn't below it
                case 5 when element.Parent is not null && other != element && !other.Ancestors().Contains(element):
                    element.Remove();
                    other.PrependChild(element);
                    break;
                case 6 when element.Parent is not null:
                    var added = Numbered(new());
                    all.Add(added);
                    element.InsertAfterSelf(added);
                    break;
            }
        }

        return given.ToString();

        void Add(OpenXmlElement parent)
        {
            var added = Numbered(new());
            all.Add(added);
            parent.AppendChild(added);
        }

        W.SdtBlock Numbered(W.SdtBlock element)
        {
            element.SetAttribute(new("n", "", $"{count++}"));
            return element;
        }
    }

    static W.Body Tree() =>
        new(
            Paragraph("p1", Run("r1", "t1", "t2"), Run("r2", "t3")),
            Paragraph("p2"),
            Paragraph("p3", Run("r3", "t4")));

    static W.Paragraph Paragraph(string name, params OpenXmlElement[] runs) =>
        new(runs)
        {
            RsidParagraphAddition = name
        };

    static W.Run Run(string name, params string[] texts) =>
        new(texts.Select(_ => new W.Text(_)))
        {
            RsidRunAddition = name
        };

    static string Name(OpenXmlElement element) =>
        element switch
        {
            W.Paragraph paragraph => paragraph.RsidParagraphAddition?.Value,
            W.Run run => run.RsidRunAddition?.Value,
            W.Text text => text.Text,
            _ => null
        } ?? element.LocalName;

    static string Names(IEnumerable<OpenXmlElement> elements) => string.Join(" ", elements.Select(Name));

    static OpenXmlElement Find(OpenXmlElement root, string name) => root.Descendants().First(_ => Name(_) == name);

    static string Walk(IEnumerable<OpenXmlElement> elements, Func<string, bool> when, Action<OpenXmlElement> change)
    {
        var given = new List<string>();
        foreach (var element in elements)
        {
            var name = Name(element);
            given.Add(name);

            // Once for each, so that one that is moved ahead isn't moved again
            if (when(name) && given.Count(_ => _ == name) == 1)
            {
                change(element);
            }
        }

        return string.Join(" ", given);
    }
}
