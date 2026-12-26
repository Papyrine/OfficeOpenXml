namespace OfficeOpenXml.Framework.Tests;

public class PrefixNameTests
{
    [Test]
    [Arguments("prefix:name", "prefix", "name")]
    [Arguments(":name", "", "name")]
    [Arguments("prefix:", "prefix", "")]
    [Arguments(":", "", "")]
    public async Task TryParsePrefixedSucceedsForOneColon(string name, string expectedPrefix, string expectedName)
    {
        await Assert.That(PrefixName.TryParsePrefixed(name, out var result)).IsTrue();
        await Assert.That(result.Prefix).IsEqualTo(expectedPrefix);
        await Assert.That(result.Name).IsEqualTo(expectedName);
    }

    [Test]
    [Arguments("")]
    [Arguments("name")]
    [Arguments("prefix:name:other")]
    [Arguments("::")]
    public async Task TryParsePrefixedFailsWithoutOneColon(string name) =>
        await Assert.That(PrefixName.TryParsePrefixed(name, out _)).IsFalse();

    // What Split(':') accepted before: exactly two parts
    [Test]
    [Arguments("prefix:name")]
    [Arguments(":name")]
    [Arguments("prefix:")]
    [Arguments(":")]
    [Arguments("")]
    [Arguments("name")]
    [Arguments("prefix:name:other")]
    [Arguments("::")]
    [Arguments("a:b:")]
    public async Task TryParsePrefixedAcceptsWhatSplitDid(string name)
    {
        var items = name.Split(':');
        var parsed = PrefixName.TryParsePrefixed(name, out var result);

        await Assert.That(parsed).IsEqualTo(items.Length == 2);
        if (parsed)
        {
            await Assert.That(result.Prefix).IsEqualTo(items[0]);
            await Assert.That(result.Name).IsEqualTo(items[1]);
        }
    }

#if NET
    [Test]
    public async Task TryParsePrefixedCreatesNoArray()
    {
        var name = "w14:paraId";

        // Both create the two strings. Split also creates an array for them.
        await Assert.That(Allocated(() => name.Split(':')) - Allocated(() => PrefixName.TryParsePrefixed(name, out _))).IsEqualTo(40);
    }

    static long Allocated(Action action)
    {
        action();

        var before = GC.GetAllocatedBytesForCurrentThread();

        action();

        return GC.GetAllocatedBytesForCurrentThread() - before;
    }
#endif
}
