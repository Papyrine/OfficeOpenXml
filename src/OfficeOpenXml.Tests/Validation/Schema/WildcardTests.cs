using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests.Validation.Schema;

/// <summary>
/// Matches children against each kind of schema wildcard, <c>xsd:any</c>.
/// </summary>
public class WildcardTests
{
    /// <param name="any">Which namespaces are allowed.</param>
    /// <param name="same">Whether a child in the namespace of its parent matches.</param>
    /// <param name="other">Whether a child in another namespace matches.</param>
    /// <param name="none">Whether a child without a namespace matches.</param>
    [Test]
    [Arguments(XsdAny.Any, true, true, true)]
    [Arguments(XsdAny.Local, false, false, true)]
    [Arguments(XsdAny.Other, false, true, true)]
    [Arguments(XsdAny.TargetNamespace, true, false, false)]
    public async Task Namespaces(object any, bool same, bool other, bool none)
    {
        var parent = new Paragraph();

        await Assert.That(Match(new Run())).IsEqualTo(same);
        await Assert.That(Match(new OpenXmlUnknownElement("a", "a", "urn:a"))).IsEqualTo(other);
        await Assert.That(Match(new OpenXmlUnknownElement("a"))).IsEqualTo(none);

        bool Match(OpenXmlElement child)
        {
            parent.RemoveAllChildren();
            parent.AppendChild(child);
            var match = new ParticleMatchInfo(child);
            var context = new ValidationContext(new OpenXmlNamespaceResolver());

            new AnyParticle((XsdAny)any, 1, 1).ParticleValidator.TryMatch(match, context);

            return match.Match == ParticleMatch.Matched;
        }
    }

    [Test]
    [Arguments(0, ParticleMatch.Nomatch)]
    [Arguments(1, ParticleMatch.Partial)]
    [Arguments(2, ParticleMatch.Matched)]
    [Arguments(3, ParticleMatch.Matched)]
    [Arguments(4, ParticleMatch.Matched)]
    public async Task Occurrences(int count, object expected)
    {
        var parent = new Paragraph();
        for (var i = 0; i < count; i++)
        {
            parent.AppendChild(new Run());
        }

        // Ends the run of children that match
        parent.AppendChild(new OpenXmlUnknownElement("a"));

        var match = new ParticleMatchInfo(parent.FirstChild!);
        var context = new ValidationContext(new OpenXmlNamespaceResolver());
        context.Stack.Push(element: parent);
        new AnyParticle(XsdAny.TargetNamespace, 2, 3).ParticleValidator.TryMatch(match, context);

        await Assert.That((object)match.Match).IsEqualTo(expected);
        await Assert.That(match.LastMatchedElement).IsSameReferenceAs(count == 0 ? null : parent.ChildElements[System.Math.Min(count, 3) - 1]);
    }

    [Test]
    [Arguments(0, false)]
    [Arguments(1, true)]
    public async Task RequiredAndExpected(int minimum, bool required)
    {
        var validator = new AnyParticle(XsdAny.Other, minimum, 1).ParticleValidator;

        await Assert.That(validator.GetRequiredElements().Count).IsEqualTo(required ? 1 : 0);
        await Assert.That(validator.GetExpectedElements().Count).IsEqualTo(1);
    }
}
