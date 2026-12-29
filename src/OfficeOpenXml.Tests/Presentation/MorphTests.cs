using OfficeOpenXml.Office2019.Presentation;
using OfficeOpenXml.Presentation;

/// <summary>
/// The Morph transition of PowerPoint 2019. The schema files don't have its namespace, so it was an unknown element.
/// </summary>
public class MorphTests
{
    /// <summary>
    /// The document was saved by PowerPoint, with one slide for each option.
    /// </summary>
    [Test]
    public async Task ReadsWhatPowerPointWrites()
    {
        using var stream = GetStream(TestFiles.Morph);
        using var document = PresentationDocument.Open(stream, false);
        var slides = document.PresentationPart!.SlideParts.Select(_ => _.Slide!).ToList();

        await Assert.That(slides.SelectMany(_ => _.Descendants<OpenXmlUnknownElement>())).IsEmpty();

        // The other transition of each slide is for the versions that don't have this one
        var options = slides
            .SelectMany(_ => _.Descendants<Transition>())
            .Select(_ => _.GetFirstChild<MorphTransition>()?.Option?.Value)
            .OfType<MorphOptionValues>();

        await Assert.That(options).IsEquivalentTo([MorphOptionValues.ByObject, MorphOptionValues.ByWord, MorphOptionValues.ByCharacter]);
    }

    [Test]
    [Arguments(FileFormatVersions.Office2007)]
    [Arguments(FileFormatVersions.Office2010)]
    [Arguments(FileFormatVersions.Office2013)]
    [Arguments(FileFormatVersions.Office2016)]
    [Arguments(FileFormatVersions.Office2019)]
    [Arguments(FileFormatVersions.Office2021)]
    [Arguments(FileFormatVersions.Microsoft365)]
    public async Task DocumentThatPowerPointSavedIsValid(FileFormatVersions version)
    {
        using var stream = GetStream(TestFiles.Morph);
        using var document = PresentationDocument.Open(stream, false);

        var errors = new OpenXmlValidator(version)
            .Validate(document)
            .Select(_ => $"{_.Id} {_.Path?.XPath}");

        await Assert.That(errors).IsEmpty();
    }

    /// <summary>
    /// Office 2019 has the namespace that <c>mc:Choice</c> requires, so that is what is left. Before, it was always the
    /// fallback.
    /// </summary>
    [Test]
    [Arguments(FileFormatVersions.Office2016, "fade")]
    [Arguments(FileFormatVersions.Office2019, "morph")]
    public async Task IsChosenForVersionsThatHaveIt(FileFormatVersions version, string expected)
    {
        using var stream = GetStream(TestFiles.Morph);
        using var document = PresentationDocument.Open(stream, false, new()
        {
            MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.ProcessAllParts, version)
        });

        var transitions = document.PresentationPart!.SlideParts.Select(_ => _.Slide!.Transition!.FirstChild!.LocalName);

        await Assert.That(transitions).IsEquivalentTo([expected, expected, expected]);
    }

    [Test]
    public async Task IsATransition()
    {
        var transition = new Transition(
            new MorphTransition
            {
                Option = MorphOptionValues.ByWord
            });

        await Assert.That(transition.OuterXml).Contains("<p159:morph option=\"byWord\" xmlns:p159=\"http://schemas.microsoft.com/office/powerpoint/2015/09/main\" />");
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(transition)).IsEmpty();
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Office2016).Validate(transition).Select(_ => _.Id)).IsEquivalentTo(["Sch_UnexpectedElementContentExpectingComplex"]);
    }

    [Test]
    public async Task OptionIsRequired()
    {
        var errors = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(new MorphTransition());

        await Assert.That(errors.Select(_ => _.Id)).IsEquivalentTo(["Sch_MissRequiredAttribute"]);
    }
}
