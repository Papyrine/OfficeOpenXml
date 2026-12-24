// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using P15 = DocumentFormat.OpenXml.Office2013.PowerPoint;

namespace DocumentFormat.OpenXml.Tests.ChartTrackingRefBased
{
    public class TestEntities
    {
        /// <summary>
        /// Gets or sets URI attribute value of PresentationPropertiesExtension
        /// </summary>
        private string ChartTrackingReferenceBasedExtUri { get; set; }

        /// <summary>
        /// Constructor
        /// Get URI attribute value of PresentationPropertiesExtension
        /// </summary>
        public TestEntities(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, false))
            {
                // Get Extension Uri value
                var chartTrackingReferenceBased = package.PresentationPart.PresentationPropertiesPart.PresentationProperties.PresentationPropertiesExtensionList.Descendants<P15.ChartTrackingReferenceBased>().Single();
                var presentationPropertiesExtension = (PresentationPropertiesExtension)chartTrackingReferenceBased.Parent;
                ChartTrackingReferenceBasedExtUri = presentationPropertiesExtension.Uri;

                if (string.IsNullOrEmpty(ChartTrackingReferenceBasedExtUri))
                {
                    throw new Exception("Uri attribute value in Extension element is not set.");
                }
            }
        }

        /// <summary>
        /// Editing chartTrackingReferenceBased element
        /// </summary>
        internal void EditElements(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, true))
            {
                var chartTrackingReferenceBased = package.PresentationPart.PresentationPropertiesPart.PresentationProperties.PresentationPropertiesExtensionList.Descendants<P15.ChartTrackingReferenceBased>().Single();
                chartTrackingReferenceBased.Val.Value = true;

                Console.WriteLine("Edited ChartTrackingReferenceBase value.");
            }
        }

        /// <summary>
        /// Verifying the chartTrackingReferenceBased element the existence
        /// </summary>
        internal async Task VerifyElements(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, false))
            {
                var chartTrackingReferenceBased = package.PresentationPart.PresentationPropertiesPart.PresentationProperties.PresentationPropertiesExtensionList.Descendants<P15.ChartTrackingReferenceBased>().Single();

                await Assert.That(chartTrackingReferenceBased.Val.Value).IsTrue().Because("UnChanged in the ChartTrackingReferenceBase element.");
            }
        }

        /// <summary>
        /// Deleting chartTrackingReferenceBased element
        /// </summary>
        internal void DeleteElements(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, true))
            {
                var presentationPropertiesExtension = package.PresentationPart.PresentationPropertiesPart.PresentationProperties.PresentationPropertiesExtensionList.Descendants<PresentationPropertiesExtension>().Where(e => e.Uri == ChartTrackingReferenceBasedExtUri).Single();
                var chartTrackingReferenceBased = presentationPropertiesExtension.Descendants<P15.ChartTrackingReferenceBased>().Single();

                chartTrackingReferenceBased.Remove();
                presentationPropertiesExtension.Remove();

                Console.WriteLine("Deleted chartTrackingReferenceBased element.");
            }
        }

        /// <summary>
        /// Verifying the chartTrackingReferenceBased element the deleting
        /// </summary>
        internal async Task VerifyDeleteElements(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, false))
            {
                var chartTrackingReferenceBasedExtCount = package.PresentationPart.PresentationPropertiesPart.PresentationProperties.PresentationPropertiesExtensionList.Descendants<PresentationPropertiesExtension>().Where(e => e.Uri == ChartTrackingReferenceBasedExtUri).Count();
                await Assert.That(chartTrackingReferenceBasedExtCount).IsEqualTo(0);

                var chartTrackingReferenceBasedCount = package.PresentationPart.PresentationPropertiesPart.PresentationProperties.PresentationPropertiesExtensionList.Descendants<P15.ChartTrackingReferenceBased>().Count();
                await Assert.That(chartTrackingReferenceBasedCount).IsEqualTo(0);
            }
        }

        /// <summary>
        /// Append the chartTrackingReferenceBased element
        /// </summary>
        internal void AddElements(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, true))
            {
                var presentationPropertiesExtension = new PresentationPropertiesExtension() { Uri = ChartTrackingReferenceBasedExtUri };
                var chartTrackingReferenceBased = new P15.ChartTrackingReferenceBased();
                chartTrackingReferenceBased.Val = true;

                presentationPropertiesExtension.AppendChild<P15.ChartTrackingReferenceBased>(chartTrackingReferenceBased);
                package.PresentationPart.PresentationPropertiesPart.PresentationProperties.PresentationPropertiesExtensionList.AppendChild<PresentationPropertiesExtension>(presentationPropertiesExtension);

                Console.WriteLine("Added ChartTrackingReferenceBased element.");
            }
        }

        /// <summary>
        /// Verifying the chartTrackingReferenceBased element the appending
        /// </summary>
        internal async Task VerifyAddElements(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, false))
            {
                var chartTrackingReferenceBasedExtCount = package.PresentationPart.PresentationPropertiesPart.PresentationProperties.PresentationPropertiesExtensionList.Descendants<PresentationPropertiesExtension>().Where(e => e.Uri == ChartTrackingReferenceBasedExtUri).Count();

                await Assert.That(chartTrackingReferenceBasedExtCount).IsEqualTo(1);

                var chartTrackingReferenceBasedCount = package.PresentationPart.PresentationPropertiesPart.PresentationProperties.PresentationPropertiesExtensionList.Descendants<P15.ChartTrackingReferenceBased>().Count();
                await Assert.That(chartTrackingReferenceBasedCount).IsEqualTo(1);
            }
        }
    }
}
