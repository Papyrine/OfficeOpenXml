using OfficeOpenXml.Generator.Models;

namespace OfficeOpenXml.Generator.Tests;

public class QNameTests
{
    /// <summary>
    /// Every culture puts "a" before "Z". Only an ordinal comparison puts the capital first, so these fail when
    /// the order depends on the culture of the computer.
    /// </summary>
    [Test]
    [Arguments("s:Z", "s:a")]
    [Arguments("Z:a", "s:a")]
    [Arguments("s:z", "s14:a")]
    [Arguments(":z", "s:a")]
    public async Task ComparesPrefixThenNameByOrdinal(string first, string second)
    {
        var smaller = QName.Parse(first);
        var larger = QName.Parse(second);

        await Assert.That(smaller.CompareTo(larger)).IsLessThan(0);
        await Assert.That(larger.CompareTo(smaller)).IsGreaterThan(0);
        await Assert.That(smaller.CompareTo(QName.Parse(first))).IsEqualTo(0);
    }

    [Test]
    public async Task NullIsNotEqualAndComesFirst()
    {
        var name = QName.Parse("s:a");
        var typed = TypedQName.Parse("s:a/s:b");

        await Assert.That(name.CompareTo(null)).IsGreaterThan(0);
        await Assert.That(typed.CompareTo(null)).IsGreaterThan(0);
        await Assert.That(name.Equals((QName?) null)).IsFalse();
    }
}
