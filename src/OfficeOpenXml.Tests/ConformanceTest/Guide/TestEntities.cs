// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Packaging;
using OfficeOpenXml.Presentation;
using A = OfficeOpenXml.Drawing;
using P15 = OfficeOpenXml.Office2013.PowerPoint;

namespace OfficeOpenXml.Tests.GuideTest
{
    public class TestEntities
    {
        #region Setting values

        // ExtendedGuide RgbColorModelHex values.
        const string Color1 = "FF0000";
        const string Color2 = "00FF00";
        const string Color3 = "0000FF";
        const string Color4 = "F0F0F0";

        // ExtendedGuide Id values.
        const uint Id1 = 1;
        const uint Id2 = 2;
        const uint Id3 = 3;
        const uint Id4 = 4;

        // sldGuideLst pos attribute values.
        readonly int position1 = 1000;
        readonly int position2 = 2000;
        readonly int position3 = 3000;
        readonly int position4 = 4000;

        // sldGuideLst orient attribute values.
        readonly DirectionValues directionValues1 = DirectionValues.Horizontal;
        readonly DirectionValues directionValues2 = DirectionValues.Vertical;
        #endregion

        /// <summary>
        /// Gets or sets URI attribute value of PresentationExtension.(Parent of P15.SlideGuideList element)
        /// </summary>
        string SldExtUri { get; set; }

        /// <summary>
        /// Gets or sets URI attribute value of PresentationExtension.(Parent of P15.NotesGuideList element)
        /// </summary>
        string NotesExtUri { get; set; }

        /// <summary>
        /// Constructor
        /// Get URI attribute value of PresentationExtension
        /// </summary>
        /// <param name="stream">Generated stream</param>
        public TestEntities(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, false))
            {
                // Get Extension Uri value. (This element is P15.SlideGuideList parent element.)
                var slideGuideList = package.PresentationPart.RootElement.Descendants<P15.SlideGuideList>().Single();
                var slideGuidePresentationExtension = (PresentationExtension)slideGuideList.Parent;
                SldExtUri = slideGuidePresentationExtension.Uri;
                if (string.IsNullOrEmpty(SldExtUri))
                {
                    throw new Exception("Uri attribute value in Extension element is not set. It element of P15.SlideGuideList parent element.");
                }

                // Get Extension Uri value. (This element is P15.SlideGuideList parent element.)
                var notesGuideList = package.PresentationPart.RootElement.Descendants<P15.NotesGuideList>().Single();
                var notesGuidePresentationExtension = (PresentationExtension)notesGuideList.Parent;
                NotesExtUri = notesGuidePresentationExtension.Uri;
                if (string.IsNullOrEmpty(NotesExtUri))
                {
                    throw new Exception("Uri attribute value in Extension element is not set. It element of P15.SlideGuideList parent element.");
                }
            }
        }

        /// <summary>
        /// Editing PresentationExtensionList element.
        /// </summary>
        /// <param name="stream">Target stream</param>
        /// <param name="log">Logger</param>
        internal void EditElement(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, true))
            {
                var presentationExtensionList = package.PresentationPart.RootElement.Descendants<PresentationExtensionList>().Single();
                var presentationExtension1 = package.PresentationPart.RootElement.Descendants<PresentationExtension>().Where(e => e.Uri == SldExtUri).Single();
                P15.ExtendedGuideList extendedGuideList1 = presentationExtension1.Descendants<P15.SlideGuideList>().Single();

                // Editing Guide(1) element
                var extendedGuide1 = extendedGuideList1.Descendants<P15.ExtendedGuide>().Where(e => e.Id == Id1).Single();
                extendedGuide1.Position = position1;
                extendedGuide1.Orientation = directionValues1;

                var rgbColorModelHex1 = extendedGuide1.Descendants<A.RgbColorModelHex>().First();
                rgbColorModelHex1.Val.Value = Color1;

                // Editing Guide(2) element
                var extendedGuide2 = extendedGuideList1.Descendants<P15.ExtendedGuide>().Where(e => e.Id == Id2).Single();
                extendedGuide2.Position = position2;
                extendedGuide2.Orientation = directionValues2;

                var rgbColorModelHex2 = extendedGuide2.Descendants<A.RgbColorModelHex>().First();
                rgbColorModelHex2.Val.Value = Color2;

                Console.WriteLine("Edited the ExtendedGuideList element.");

                var presentationExtension2 = package.PresentationPart.RootElement.Descendants<PresentationExtension>().Where(e => e.Uri == NotesExtUri).Single();

                var notesGuideList = presentationExtension2.Descendants<P15.NotesGuideList>().Single();

                // Editing Guide(NotesGuide_1) element
                var extendedGuide3 = notesGuideList.Descendants<P15.ExtendedGuide>().Where(e => e.Id == Id1).Single();
                extendedGuide3.Position = position3;
                extendedGuide3.Orientation = directionValues2;

                var rgbColorModelHex3 = extendedGuide3.Descendants<A.RgbColorModelHex>().First();
                rgbColorModelHex3.Val.Value = Color3;

                // Editing Guide(NotesGuide_2) element
                var extendedGuide4 = notesGuideList.Descendants<P15.ExtendedGuide>().Where(e => e.Id == Id2).Single();
                extendedGuide4.Position = position4;
                extendedGuide4.Orientation = directionValues1;

                var rgbColorModelHex4 = extendedGuide4.Descendants<A.RgbColorModelHex>().First();
                rgbColorModelHex4.Val.Value = Color4;

                Console.WriteLine("Edited the NotesGuideList element.");
            }
        }

        /// <summary>
        /// Verifying PresentationExtensionList element.
        /// </summary>
        /// <param name="stream">Target stream</param>
        /// <param name="log">Logger</param>
        internal async Task VerifyElement(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, false))
            {
                // Verify ExtendedGuideList
                var presentationExtensionList = package.PresentationPart.RootElement.Descendants<PresentationExtensionList>().Single();
                var presentationExtension1 = package.PresentationPart.RootElement.Descendants<PresentationExtension>().Where(e => e.Uri == SldExtUri).Single();
                P15.ExtendedGuideList extendedGuideList1 = presentationExtension1.Descendants<P15.SlideGuideList>().Single();

                // Verifying Guide(1) element
                var extendedGuide1 = extendedGuideList1.Descendants<P15.ExtendedGuide>().Where(e => e.Id == Id1).Single();

                await Assert.That(extendedGuide1.Position.Value).IsEqualTo(position1);
                await Assert.That(extendedGuide1.Orientation.Value).IsEqualTo(directionValues1);
                var rgbColorModelHex1 = extendedGuide1.Descendants<A.RgbColorModelHex>().First();
                await Assert.That(rgbColorModelHex1.Val.Value).IsEqualTo(Color1);

                // Verifying Guide(2) element
                var extendedGuide2 = extendedGuideList1.Descendants<P15.ExtendedGuide>().Where(e => e.Id == Id2).Single();

                await Assert.That(extendedGuide2.Position.Value).IsEqualTo(position2);
                await Assert.That(extendedGuide2.Orientation.Value).IsEqualTo(directionValues2);
                var rgbColorModelHex2 = extendedGuide2.Descendants<A.RgbColorModelHex>().First();
                await Assert.That(rgbColorModelHex2.Val.Value).IsEqualTo(Color2);

                // Verify NotesGuideList
                var presentationExtension2 = package.PresentationPart.RootElement.Descendants<PresentationExtension>().Where(e => e.Uri == NotesExtUri).Single();
                var notesGuideList = presentationExtension2.Descendants<P15.NotesGuideList>().Single();

                // Verifying Guide(1) element
                var extendedGuide3 = notesGuideList.Descendants<P15.ExtendedGuide>().Where(e => e.Id == Id1).Single();

                await Assert.That(extendedGuide3.Position.Value).IsEqualTo(position3);
                await Assert.That(extendedGuide3.Orientation.Value).IsEqualTo(directionValues2);
                var rgbColorModelHex3 = extendedGuide3.Descendants<A.RgbColorModelHex>().First();
                await Assert.That(rgbColorModelHex3.Val.Value).IsEqualTo(Color3);

                // Verifying Guide(2) element
                var extendedGuide4 = notesGuideList.Descendants<P15.ExtendedGuide>().Where(e => e.Id == Id2).Single();

                await Assert.That(extendedGuide4.Position.Value).IsEqualTo(position4);
                await Assert.That(extendedGuide4.Orientation.Value).IsEqualTo(directionValues1);
                var rgbColorModelHex4 = extendedGuide4.Descendants<A.RgbColorModelHex>().First();
                await Assert.That(rgbColorModelHex4.Val.Value).IsEqualTo(Color4);
            }
        }

        /// <summary>
        /// Deleting PresentationExtensionList element.
        /// </summary>
        /// <param name="stream">Target stream</param>
        /// <param name="log">Logger</param>
        internal void DeleteElement(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, true))
            {
                // Delete RgbColorModelHex element
                foreach (var rgbColorModelHex in package.PresentationPart.RootElement.Descendants<A.RgbColorModelHex>())
                {
                    rgbColorModelHex.Remove();
                }

                Console.WriteLine("Deleted the RgbColorModelHex element.");

                // Delete ColorType element
                foreach (var colorType in package.PresentationPart.RootElement.Descendants<P15.ColorType>())
                {
                    colorType.Remove();
                }

                Console.WriteLine("Deleted the ColorType element.");

                // Delete ExtendedGuide element
                foreach (var extendedGuide in package.PresentationPart.RootElement.Descendants<P15.ExtendedGuide>())
                {
                    extendedGuide.Remove();
                }

                Console.WriteLine("Deleted the ExtendedGuide element.");

                // Delete ExtendedGuideList element(P15.ExtendedGuideList = P15.SlideGuideList)
                foreach (P15.ExtendedGuideList extendedGuideList in package.PresentationPart.RootElement.Descendants<P15.SlideGuideList>())
                {
                    extendedGuideList.Remove();
                }

                Console.WriteLine("Deleted the ExtendedGuideList element.");

                // Delete PresentationExtension element
                foreach (var presentationExtension in package.PresentationPart.RootElement.Descendants<PresentationExtension>())
                {
                    presentationExtension.Remove();
                }

                Console.WriteLine("Deleted the PresentationExtension element.");

                // Delete PresentationExtensionList element
                var presentationExtensionList = package.PresentationPart.RootElement.Descendants<PresentationExtensionList>().Single();
                presentationExtensionList.Remove();
                Console.WriteLine("Deleted the PresentationExtensionList element.");
            }
        }

        /// <summary>
        /// Verifying PresentationExtensionList element.
        /// </summary>
        /// <param name="stream">Target stream</param>
        /// <param name="log">Logger</param>
        internal async Task VerifyDeletedElement(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, false))
            {
                await Assert.That(!package.PresentationPart.RootElement.Descendants<PresentationExtensionList>().Any()).IsTrue().Because("Exist PresentationExtensionList element.");

                await Assert.That(!package.PresentationPart.RootElement.Descendants<PresentationExtension>().Any()).IsTrue().Because("Exist PresentationExtension element.");

                await Assert.That(!package.PresentationPart.RootElement.Descendants<P15.SlideGuideList>().Any()).IsTrue().Because("Exist ExtendedGuideList element.");

                await Assert.That(!package.PresentationPart.RootElement.Descendants<P15.ExtendedGuide>().Any()).IsTrue().Because("Exist ExtendedGuide element.");

                await Assert.That(!package.PresentationPart.RootElement.Descendants<P15.ColorType>().Any()).IsTrue().Because("Exist ColorType element.");

                await Assert.That(!package.PresentationPart.RootElement.Descendants<A.RgbColorModelHex>().Any()).IsTrue().Because("Exist RgbColorModelHex element.");
            }
        }

        /// <summary>
        /// Adding PresentationExtensionList element.
        /// </summary>
        /// <param name="stream">Target stream</param>
        /// <param name="log">Logger</param>
        internal void AddElement(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, true))
            {
                // Adding Guide element
                var rgbColorModelHex1 = new A.RgbColorModelHex
                {
                    Val = Color3
                };
                var colorType1 = new P15.ColorType();
                var extendedGuide1 = new P15.ExtendedGuide
                {
                    Id = Id3,
                    Position = position3,
                    Orientation = directionValues2
                };
                var slideGuideList = new P15.SlideGuideList();
                var presentationExtension1 = new PresentationExtension
                {
                    Uri = SldExtUri
                };
                var presentationExtensionList = new PresentationExtensionList();

                colorType1.AppendChild<A.RgbColorModelHex>(rgbColorModelHex1);
                Console.WriteLine("Added RgbColorModelHex element. It SlideGuideList.");

                extendedGuide1.AppendChild<P15.ColorType>(colorType1);
                Console.WriteLine("Added ColorType element. It SlideGuideList.");

                slideGuideList.AppendChild<P15.ExtendedGuide>(extendedGuide1);
                Console.WriteLine("Added ExtendedGuide element. It SlideGuideList.");

                presentationExtension1.AppendChild<P15.SlideGuideList>(slideGuideList);
                Console.WriteLine("Added SlideGuideList element. It SlideGuideList.");

                presentationExtensionList.AppendChild<PresentationExtension>(presentationExtension1);
                Console.WriteLine("Added PresentationExtension element. It SlideGuideList.");

                // Adding NotesGuide element
                var rgbColorModelHex2 = new A.RgbColorModelHex
                {
                    Val = Color4
                };
                var colorType2 = new P15.ColorType();
                var extendedGuide2 = new P15.ExtendedGuide
                {
                    Id = Id4,
                    Position = position4,
                    Orientation = directionValues2
                };
                var notesGuideList = new P15.NotesGuideList();
                var presentationExtension2 = new PresentationExtension
                {
                    Uri = NotesExtUri
                };

                colorType2.AppendChild<A.RgbColorModelHex>(rgbColorModelHex2);
                Console.WriteLine("Added RgbColorModelHex element. It SlideGuideList.");

                extendedGuide2.AppendChild<P15.ColorType>(colorType2);
                Console.WriteLine("Added ColorType element. It SlideGuideList.");

                notesGuideList.AppendChild<P15.ExtendedGuide>(extendedGuide2);
                Console.WriteLine("Added ExtendedGuide element. It SlideGuideList.");

                presentationExtension2.AppendChild<P15.NotesGuideList>(notesGuideList);
                Console.WriteLine("Added SlideGuideList element. It SlideGuideList.");

                presentationExtensionList.AppendChild<PresentationExtension>(presentationExtension2);
                Console.WriteLine("Added PresentationExtension element. It SlideGuideList.");

                package.PresentationPart.Presentation.Append(presentationExtensionList);
                Console.WriteLine("Added PresentationExtensionList element. It SlideGuideList.");
            }
        }

        /// <summary>
        /// Verifying PresentationExtensionList element.
        /// </summary>
        /// <param name="stream">Target stream</param>
        /// <param name="log">Logger</param>
        internal async Task VerifyAddedElemenet(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, false))
            {
                var presentationExtensionList = package.PresentationPart.RootElement.Descendants<PresentationExtensionList>().Single();
                await Assert.That(package.PresentationPart.RootElement.Descendants<PresentationExtensionList>()).HasSingleItem();

                var presentationExtension1 = presentationExtensionList.Descendants<PresentationExtension>().Where(e => e.Uri == SldExtUri).Single();
                await Assert.That(presentationExtension1).HasSingleItem();

                await Assert.That(presentationExtension1.Descendants<P15.SlideGuideList>()).HasSingleItem();
                await Assert.That(presentationExtension1.Descendants<P15.ExtendedGuide>()).HasSingleItem();
                await Assert.That(presentationExtension1.Descendants<P15.ColorType>()).HasSingleItem();
                await Assert.That(presentationExtension1.Descendants<A.RgbColorModelHex>()).HasSingleItem();

                var presentationExtension2 = presentationExtensionList.Descendants<PresentationExtension>().Where(e => e.Uri == NotesExtUri).Single();
                await Assert.That(presentationExtension2).HasSingleItem();

                await Assert.That(presentationExtension2.Descendants<P15.NotesGuideList>()).HasSingleItem();
                await Assert.That(presentationExtension2.Descendants<P15.ExtendedGuide>()).HasSingleItem();
                await Assert.That(presentationExtension2.Descendants<P15.ColorType>()).HasSingleItem();
                await Assert.That(presentationExtension2.Descendants<A.RgbColorModelHex>()).HasSingleItem();
            }
        }
    }
}
