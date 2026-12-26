// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests;

/// <summary>
/// This is a test class for ListValueTest and is intended
/// to contain all ListValueTest Unit Tests
/// </summary>
public class ListValueTest
{
    /// <summary>
    /// ListValueSanityTest.
    /// </summary>
    [Test]
    public async Task ListValueSanityTest()
    {
        var target = new ListValue<StringValue>();
        await Assert.That(target.InnerText).IsNull();
        await Assert.That(target.Items).IsNotNull();

        target.Items.Add(new("Item1"));
        await Assert.That(target.Items).IsNotNull();
        await Assert.That(target.InnerText).IsNotNull();
        await Assert.That(target.Items.First().ToString()).IsEqualTo("Item1");
        await Assert.That((string?) target).IsEqualTo("Item1");

        target.Items.Add(new("Item2"));
        await Assert.That(target.Items).IsNotNull();
        await Assert.That(target.InnerText).IsNotNull();
        await Assert.That(target.Items.ElementAt(1).ToString()).IsEqualTo("Item2");
        await Assert.That(target.ToString()).IsEqualTo("Item1 Item2");

        target.InnerText = "Item3 Item4";
        await Assert.That(target.Items).IsNotNull();
        await Assert.That(target.InnerText).IsNotNull();
        await Assert.That(target.Items.Count).IsEqualTo(2);
        await Assert.That(target.Items.First().ToString()).IsEqualTo("Item3");
        await Assert.That(target.Items.ElementAt(1).ToString()).IsEqualTo("Item4");

        var target2 = new ListValue<StringValue>(target);
        await Assert.That(target2.Items).IsNotNull();
        await Assert.That(target2.InnerText).IsNotNull();
        await Assert.That(target2.Items.Count).IsEqualTo(2);
        await Assert.That(target2.Items.First().ToString()).IsEqualTo("Item3");
        await Assert.That(target2.Items.ElementAt(1).ToString()).IsEqualTo("Item4");
    }

    // Reading the items used to throw away the text, which was then written again with single spaces
    [Test]
    public async Task ReadingTheItemsKeepsTheText()
    {
        var target = new ListValue<StringValue>
        {
            InnerText = "  A1 \t B2\n"
        };

        await Assert.That(target.HasValue).IsTrue();
        await Assert.That(target.Items.Count).IsEqualTo(2);
        await Assert.That(target.Select(_ => _.Value!)).IsEquivalentTo(["A1", "B2"], CollectionOrdering.Matching);
        await Assert.That(target.InnerText).IsEqualTo("  A1 \t B2\n");
    }

    // An item doesn't know its list. The list returned the text it had kept, so the change was lost.
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task ChangingAnItemChangesTheText(bool hasValueFirst)
    {
        var target = new ListValue<StringValue>
        {
            InnerText = "  A1   B2 "
        };

        if (hasValueFirst)
        {
            await Assert.That(target.HasValue).IsTrue();
        }

        var item = target.Items.First();
        await Assert.That(target.InnerText).IsEqualTo("  A1   B2 ");

        item.Value = "C3";
        await Assert.That(target.InnerText).IsEqualTo("C3 B2");
        await Assert.That(target.ToString()).IsEqualTo("C3 B2");
        await Assert.That((string?) target).IsEqualTo("C3 B2");

        item.InnerText = "D4";
        await Assert.That(target.InnerText).IsEqualTo("D4 B2");

        target.Items.Last().Value = "E5";
        await Assert.That(target.InnerText).IsEqualTo("D4 E5");
    }

    [Test]
    public async Task ChangingAnItemOfAListMadeFromValuesChangesTheText()
    {
        var target = new ListValue<StringValue>([new("A1"), new("B2")]);
        await Assert.That(target.InnerText).IsEqualTo("A1 B2");

        target.Items.First().Value = "C3";
        await Assert.That(target.InnerText).IsEqualTo("C3 B2");

        target.Items.Add(new("D4"));
        await Assert.That(target.InnerText).IsEqualTo("C3 B2 D4");

        target.Items.Last().Value = "E5";
        await Assert.That(target.InnerText).IsEqualTo("C3 B2 E5");
    }

    [Test]
    public async Task ChangingATypedItemChangesTheText()
    {
        var target = new ListValue<Int32Value>
        {
            InnerText = "007 8"
        };

        var item = target.Items.First();
        await Assert.That(item.Value).IsEqualTo(7);
        await Assert.That(target.IsValid).IsTrue();
        await Assert.That(target.InnerText).IsEqualTo("007 8");

        item.Value = 9;
        await Assert.That(target.InnerText).IsEqualTo("9 8");

        item.InnerText = "nine";
        await Assert.That(target.InnerText).IsEqualTo("nine 8");
        await Assert.That(target.IsValid).IsFalse();
    }

    // The items are compared with the text, so texts that can't be split into the same items again are never kept
    [Test]
    public async Task ItemsThatAreEmptyOrHaveSpacesAreWrittenAsTheyAre()
    {
        var target = new ListValue<StringValue>();
        target.Items.Add(new("a b"));
        target.Items.Add(new(string.Empty));
        target.Items.Add(new("c"));

        await Assert.That(target.InnerText).IsEqualTo("a b  c");
        await Assert.That(target.InnerText).IsEqualTo("a b  c");

        target.Items.Last().Value = "d";
        await Assert.That(target.InnerText).IsEqualTo("a b  d");

        target.Items.ElementAt(1).Value = "e";
        await Assert.That(target.InnerText).IsEqualTo("a b e d");
    }

    [Test]
    public async Task ItemInTwoListsChangesBoth()
    {
        var shared = new StringValue("A1");
        var first = new ListValue<StringValue>();
        first.Items.Add(shared);
        var second = new ListValue<StringValue>
        {
            InnerText = "B2"
        };
        second.Items.Add(shared);

        await Assert.That(first.InnerText).IsEqualTo("A1");
        await Assert.That(second.InnerText).IsEqualTo("B2 A1");

        shared.Value = "C3";

        await Assert.That(second.InnerText).IsEqualTo("B2 C3");
        await Assert.That(first.InnerText).IsEqualTo("C3");
        await Assert.That(second.InnerText).IsEqualTo("B2 C3");
    }

    [Test]
    public async Task CloneHasTheChangedItemsAndItsOwnCopies()
    {
        var target = new ListValue<StringValue>
        {
            InnerText = "A1 B2"
        };
        await Assert.That(target.HasValue).IsTrue();
        target.Items.First().Value = "C3";

        var clone = (ListValue<StringValue>) target.Clone();
        await Assert.That(clone.InnerText).IsEqualTo("C3 B2");

        clone.Items.First().Value = "D4";
        await Assert.That(clone.InnerText).IsEqualTo("D4 B2");
        await Assert.That(target.InnerText).IsEqualTo("C3 B2");
    }

    // Saving looks at IsAsLoaded to find the values that were changed
    [Test]
    public async Task IsAsLoadedFollowsTheItems()
    {
        var target = new ListValue<StringValue>
        {
            InnerText = "A1  B2"
        };
        await Assert.That(target.IsAsLoaded).IsFalse();

        target.MarkAsLoaded();
        await Assert.That(target.HasValue).IsTrue();
        var item = target.Items.First();
        await Assert.That(target.Count()).IsEqualTo(2);
        await Assert.That(target.IsAsLoaded).IsTrue();

        // The text wasn't read in between, so the list can still tell that it has what was loaded
        item.Value = "C3";
        await Assert.That(target.IsAsLoaded).IsFalse();
        item.Value = "A1";
        await Assert.That(target.IsAsLoaded).IsTrue();
        await Assert.That(target.InnerText).IsEqualTo("A1  B2");

        // Reading the text writes it for the changed item. The list is changed from then on.
        item.Value = "C3";
        await Assert.That(target.InnerText).IsEqualTo("C3 B2");
        await Assert.That(target.IsAsLoaded).IsFalse();
        item.Value = "A1";
        await Assert.That(target.IsAsLoaded).IsFalse();
        await Assert.That(target.InnerText).IsEqualTo("A1 B2");

        target.InnerText = "A1  B2";
        target.MarkAsLoaded();
        target.Items.Add(new("C3"));
        await Assert.That(target.IsAsLoaded).IsFalse();
    }
}
