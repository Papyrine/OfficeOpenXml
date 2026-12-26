namespace OfficeOpenXml.Tests;

public class IdPartPairTests
{
    // A default pair has no id. On .NET Framework, HashCode.Add throws for null when it is also given a comparer.
    [Test]
    public async Task DefaultPairHasAHashCode()
    {
        var pair = default(IdPartPair);

        await Assert.That(pair.GetHashCode()).IsEqualTo(default(IdPartPair).GetHashCode());
        await Assert.That(pair).IsEqualTo(default(IdPartPair));
    }

    [Test]
    public async Task PairsWithTheSameIdHaveTheSameHashCode()
    {
        using var stream = new MemoryStream();
        using var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);
        var part = document.AddMainDocumentPart();

        var pair = new IdPartPair("rId1", part);
        var same = new IdPartPair("rId1", part);

        await Assert.That(same).IsEqualTo(pair);
        await Assert.That(same.GetHashCode()).IsEqualTo(pair.GetHashCode());
        await Assert.That(pair.RelationshipId).IsEqualTo("rId1");
        await Assert.That(pair.OpenXmlPart).IsSameReferenceAs(part);
    }
}
