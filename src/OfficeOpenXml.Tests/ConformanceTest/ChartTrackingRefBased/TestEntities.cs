// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Presentation;
using P15 = OfficeOpenXml.Office2013.PowerPoint;

namespace OfficeOpenXml.Tests.ChartTrackingRefBased;

public class TestEntities
{
    /// <summary>
    /// Gets the URI attribute value of PresentationPropertiesExtension
    /// </summary>
    string? ChartTrackingReferenceBasedExtUri { get; }

    /// <summary>
    /// Constructor
    /// Get URI attribute value of PresentationPropertiesExtension
    /// </summary>
    public TestEntities(Stream stream)
    {
        using var package = PresentationDocument.Open(stream, false);
        // Get Extension Uri value
        var chartTrackingReferenceBased = package.PresentationPart!.PresentationPropertiesPart!.PresentationProperties!.PresentationPropertiesExtensionList!.Descendants<P15.ChartTrackingReferenceBased>().Single();
        var presentationPropertiesExtension = (PresentationPropertiesExtension)chartTrackingReferenceBased.Parent!;
        ChartTrackingReferenceBasedExtUri = presentationPropertiesExtension.Uri;

        if (string.IsNullOrEmpty(ChartTrackingReferenceBasedExtUri))
        {
            throw new("Uri attribute value in Extension element is not set.");
        }
    }

    /// <summary>
    /// Editing chartTrackingReferenceBased element
    /// </summary>
    internal static void EditElements(Stream stream)
    {
        using var package = PresentationDocument.Open(stream, true);
        var chartTrackingReferenceBased = package.PresentationPart!.PresentationPropertiesPart!.PresentationProperties!.PresentationPropertiesExtensionList!.Descendants<P15.ChartTrackingReferenceBased>().Single();
        chartTrackingReferenceBased.Val!.Value = true;
    }

    /// <summary>
    /// Verifying the chartTrackingReferenceBased element the existence
    /// </summary>
    internal static async Task VerifyElements(Stream stream)
    {
        using var package = PresentationDocument.Open(stream, false);
        var chartTrackingReferenceBased = package.PresentationPart!.PresentationPropertiesPart!.PresentationProperties!.PresentationPropertiesExtensionList!.Descendants<P15.ChartTrackingReferenceBased>().Single();

        await Assert.That(chartTrackingReferenceBased.Val!.Value).IsTrue().Because("UnChanged in the ChartTrackingReferenceBase element.");
    }

    /// <summary>
    /// Deleting chartTrackingReferenceBased element
    /// </summary>
    internal void DeleteElements(Stream stream)
    {
        using var package = PresentationDocument.Open(stream, true);
        var presentationPropertiesExtension = package.PresentationPart!.PresentationPropertiesPart!.PresentationProperties!.PresentationPropertiesExtensionList!.Descendants<PresentationPropertiesExtension>().Single(e => e.Uri == ChartTrackingReferenceBasedExtUri);
        var chartTrackingReferenceBased = presentationPropertiesExtension.Descendants<P15.ChartTrackingReferenceBased>().Single();

        chartTrackingReferenceBased.Remove();
        presentationPropertiesExtension.Remove();
    }

    /// <summary>
    /// Verifying the chartTrackingReferenceBased element the deleting
    /// </summary>
    internal async Task VerifyDeleteElements(Stream stream)
    {
        using var package = PresentationDocument.Open(stream, false);
        var chartTrackingReferenceBasedExtCount = package.PresentationPart!.PresentationPropertiesPart!.PresentationProperties!.PresentationPropertiesExtensionList!.Descendants<PresentationPropertiesExtension>().Count(e => e.Uri == ChartTrackingReferenceBasedExtUri);
        await Assert.That(chartTrackingReferenceBasedExtCount).IsEqualTo(0);

        var chartTrackingReferenceBasedCount = package.PresentationPart.PresentationPropertiesPart.PresentationProperties.PresentationPropertiesExtensionList.Descendants<P15.ChartTrackingReferenceBased>().Count();
        await Assert.That(chartTrackingReferenceBasedCount).IsEqualTo(0);
    }

    /// <summary>
    /// Append the chartTrackingReferenceBased element
    /// </summary>
    internal void AddElements(Stream stream)
    {
        using var package = PresentationDocument.Open(stream, true);
        var presentationPropertiesExtension = new PresentationPropertiesExtension
        {
            Uri = ChartTrackingReferenceBasedExtUri
        };
        var chartTrackingReferenceBased = new P15.ChartTrackingReferenceBased
        {
            Val = true
        };

        presentationPropertiesExtension.AppendChild(chartTrackingReferenceBased);
        package.PresentationPart!.PresentationPropertiesPart!.PresentationProperties!.PresentationPropertiesExtensionList!.AppendChild(presentationPropertiesExtension);
    }

    /// <summary>
    /// Verifying the chartTrackingReferenceBased element the appending
    /// </summary>
    internal async Task VerifyAddElements(Stream stream)
    {
        using var package = PresentationDocument.Open(stream, false);
        var chartTrackingReferenceBasedExtCount = package.PresentationPart!.PresentationPropertiesPart!.PresentationProperties!.PresentationPropertiesExtensionList!.Descendants<PresentationPropertiesExtension>().Count(e => e.Uri == ChartTrackingReferenceBasedExtUri);

        await Assert.That(chartTrackingReferenceBasedExtCount).IsEqualTo(1);

        var chartTrackingReferenceBasedCount = package.PresentationPart.PresentationPropertiesPart.PresentationProperties.PresentationPropertiesExtensionList.Descendants<P15.ChartTrackingReferenceBased>().Count();
        await Assert.That(chartTrackingReferenceBasedCount).IsEqualTo(1);
    }
}
