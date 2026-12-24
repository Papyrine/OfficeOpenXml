// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Tests
{
    /// <summary>
    /// Summary description for McValidationTest
    /// </summary>
    public class McValidationTest
    {
        /// <summary>
        /// Test ACB syntax
        /// </summary>
        [Test]
        public async Task AcbSyntaxValidationTest()
        {
            var log = new ValidationLog();
            var validator = new DocumentValidator(new ValidationCache(FileFormatVersions.Office2007));
            var element = new Run();
            var acFallback = new AlternateContentFallback();
            var ac = element.AppendChild(new AlternateContent());
            log.Validate(validator, ac);

            // Error case: must have one choice, can not have AlternateContent as ID

            ac.AddNamespaceDeclaration("o15", "http://o15.com");

            // ac.NamespaceDeclarations
            ac.AppendChild(new AlternateContentChoice
            {
                Requires = "o15"
            });
            log.Validate(validator, ac);

            ac.AddNamespaceDeclaration("o14", "http://o14.com");
            ac.PrependChild(new AlternateContentChoice
            {
                Requires = "o14"
            });
            log.Validate(validator, ac);

            ac.AppendChild(acFallback);
            log.Validate(validator, ac);

            // Error case: should not contains AlternateContent directly as child.
            ac.AppendChild(new AlternateContent());
            log.Validate(validator, ac);
            ac.RemoveChild(ac.LastChild);

            // Error case: can only contains one Fallback.
            ac.AppendChild(new AlternateContentFallback());
            log.Validate(validator, ac);
            ac.RemoveChild(ac.LastChild);

            ac.RemoveChild(acFallback);

            // Error case: wrong sequence
            ac.PrependChild(acFallback);
            log.Validate(validator, ac);
            ac.RemoveChild(acFallback);
            ac.Append(acFallback);

            var langAttribute = new OpenXmlAttribute("xml:lang", "http://www.w3.org/XML/1998/namespace", "en-us");
            ac.SetAttribute(langAttribute);
            log.Validate(validator, ac);
            ac.RemoveAttribute(langAttribute.LocalName, langAttribute.NamespaceUri);

            ac.FirstChild.SetAttribute(langAttribute);
            log.Validate(validator, ac);
            ac.FirstChild.RemoveAttribute(langAttribute.LocalName, langAttribute.NamespaceUri);

            ac.LastChild.SetAttribute(langAttribute);
            log.Validate(validator, ac);
            ac.LastChild.RemoveAttribute(langAttribute.LocalName, langAttribute.NamespaceUri);

            var choice1 = ac.FirstChild as AlternateContentChoice;
            choice1.Requires = "o17 o15";
            log.Validate(validator, ac);

            choice1.Requires = null;
            log.Validate(validator, ac);

            await Verify(log.ToString());
        }

        /// <summary>
        /// Test compatibility-rule attributes
        /// </summary>
        [Test]
        public async Task CompatibilityRuleAttributesValidationTest()
        {
            var log = new ValidationLog();
            var validator = new DocumentValidator(new ValidationCache(FileFormatVersions.Office2007));
            var element = new Paragraph();
            var run = new Run();

            element.AppendChild(run);

            log.Validate(validator, element);

            element.AddNamespaceDeclaration("o15", "http://o15.com");
            log.Validate(validator, element);

            run.MCAttributes = new MarkupCompatibilityAttributes();
            run.MCAttributes.Ignorable = "o15";
            log.Validate(validator, element);

            run.AddNamespaceDeclaration("w15", "http://w15.com");
            log.Validate(validator, element);

            run.MCAttributes.Ignorable = "o15 w15";
            log.Validate(validator, element);

            run.MCAttributes.PreserveAttributes = "  o15:id w15:*";
            run.MCAttributes.PreserveElements = "o15:*  w15:*  ";
            run.MCAttributes.ProcessContent = "  o15:newE   w15:newW  ";
            log.Validate(validator, element);

            run.MCAttributes.PreserveElements = "x15:* ";
            log.Validate(validator, element);

            run.MCAttributes.Ignorable = null;
            run.MCAttributes.PreserveAttributes = null;
            run.MCAttributes.PreserveElements = "w15:*";
            run.MCAttributes.ProcessContent = string.Empty;
            log.Validate(validator, element);

            run.MCAttributes.Ignorable = "o15";
            run.MCAttributes.PreserveAttributes = string.Empty;
            run.MCAttributes.PreserveElements = "w15:*";
            log.Validate(validator, element);
            run.MCAttributes.PreserveElements = null;

            run.MCAttributes.ProcessContent = "w14:newW";
            log.Validate(validator, element);
            run.MCAttributes.ProcessContent = null;

            var spaceAttribute = new OpenXmlAttribute("xml:space", "http://www.w3.org/XML/1998/namespace", "preserve");
            run.MCAttributes.ProcessContent = "o15:newP";
            run.SetAttribute(spaceAttribute);
            log.Validate(validator, element);
            run.MCAttributes.ProcessContent = null;

            run.SetAttribute(new OpenXmlAttribute("o15:id", "http://o15.com", "1"));
            log.Validate(validator, element);

            run.MCAttributes.Ignorable = "o15 w15 x15";
            log.Validate(validator, element);

            run.MCAttributes.Ignorable = "o15 w15";
            run.SetAttribute(new OpenXmlAttribute("x15:id", "http://x15.com", "1"));
            log.Validate(validator, element);

            await Verify(log.ToString());
        }

        /// <summary>
        /// Test the following functions.
        /// GetFirstChildMc(this OpenXmlElement parent, MCContext mcContext, MCMode mcMode)
        /// GetNextChildMc(this OpenXmlElement parent, OpenXmlElement child, MCContext mcContext, MCMode mcMode)
        /// </summary>
        [Test]
        public async Task GetChildMcTest()
        {
            var mcContext = new MCContext(new OpenXmlNamespaceResolver());
            ParagraphProperties pPr;
            Run run1, run2;
            var p = new Paragraph(
                pPr = new ParagraphProperties
                {
                    WordWrap = new WordWrap
                    {
                        Val = true
                    }
                },
                new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- comments -->"),
                run1 = new Run(new Text("Text 1.")),
                run2 = new Run(new Text("Text 2.")));

            var target = p.GetFirstChildMc(mcContext, FileFormatVersions.Office2007);
            await Assert.That(target).IsSameReferenceAs(pPr);
            target = p.GetNextChildMc(target, mcContext, FileFormatVersions.Office2007);
            await Assert.That(target).IsSameReferenceAs(run1);
            target = p.GetNextChildMc(target, mcContext, FileFormatVersions.Office2007);
            await Assert.That(target).IsSameReferenceAs(run2);

            var ignorableElement = new OpenXmlUnknownElement("w14test", "span", "http://w14.com");
            p.AddNamespaceDeclaration("w14test", "http://w14.com");

            ignorableElement.MCAttributes = new MarkupCompatibilityAttributes
            {
                Ignorable = "w14test"
            };
            p.InsertAfter(ignorableElement, pPr);

            mcContext = new MCContext(new OpenXmlNamespaceResolver());
            target = p.GetFirstChildMc(mcContext, FileFormatVersions.Office2007);
            await Assert.That(target).IsSameReferenceAs(pPr);
            target = p.GetNextChildMc(target, mcContext, FileFormatVersions.Office2007);
            await Assert.That(target).IsSameReferenceAs(run1);
            target = p.GetNextChildMc(target, mcContext, FileFormatVersions.Office2007);
            await Assert.That(target).IsSameReferenceAs(run2);

            var runInAcb = new Run(new Text("Text in ACB."));
            var acb = new AlternateContent(
                new AlternateContentChoice
                {
                    Requires = "w14test"
                },
                new AlternateContentFallback(runInAcb));
            p.InsertAfter(acb, pPr);

            mcContext = new MCContext(new OpenXmlNamespaceResolver());
            target = p.GetFirstChildMc(mcContext, FileFormatVersions.Office2007);
            await Assert.That(target).IsSameReferenceAs(pPr);
            target = p.GetNextChildMc(target, mcContext, FileFormatVersions.Office2007);
            await Assert.That(target).IsSameReferenceAs(runInAcb);
            target = p.GetNextChildMc(target, mcContext, FileFormatVersions.Office2007);
            await Assert.That(target).IsSameReferenceAs(run1);
            target = p.GetNextChildMc(target, mcContext, FileFormatVersions.Office2007);
            await Assert.That(target).IsSameReferenceAs(run2);
        }

        /// <summary>
        /// Validating MC.
        /// </summary>
        [Test]
        public async Task AcbValidationTest()
        {
            var mcContext = new MCContext(new OpenXmlNamespaceResolver());
            ParagraphProperties pPr;
            Run run1, run2;
            var p = new Paragraph(
                pPr = new ParagraphProperties
                {
                    WordWrap = new WordWrap
                    {
                        Val = true
                    }
                },
                new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- comments -->"),
                run1 = new Run(new Text("Text 1.")),
                run2 = new Run(new Text("Text 2.")));

            p.AddNamespaceDeclaration("w14test", "http://w14.com");

            var ignorableElement = new OpenXmlUnknownElement("w14test", "span", "http://w14.com");
            ignorableElement.MCAttributes = new MarkupCompatibilityAttributes
            {
                Ignorable = "w14test"
            };
            p.InsertAfter(ignorableElement, pPr);

            var runInAcb = new Run(new Text("Text in ACB."));
            var run2InAcb = new Run(new Text("Text 2 in ACB."));
            var acb = new AlternateContent(
                new AlternateContentChoice
                {
                    Requires = "w14test"
                },
                new AlternateContentFallback(runInAcb, run2InAcb));
            p.InsertAfter(acb, pPr);

            var validator = new OpenXmlValidator();
            var errors = validator.Validate(p);
            await Assert.That(errors).IsEmpty();

            p.AppendChild(new OpenXmlUnknownElement("w15test", "art", "http://w15.com"));
            errors = validator.Validate(p);
            await Assert.That(errors).HasSingleItem();
            p.RemoveChild(p.LastChild);

            acb.LastChild.Append(new OpenXmlUnknownElement("w15test", "art", "http://w15.com"));
            errors = validator.Validate(p);
            await Assert.That(errors).HasSingleItem();
        }

        /// <summary>
        /// Validating content under ACB.
        /// </summary>
        [Test]
        public async Task AcbContentValidationTest2007()
        {
            var xml = "<w:p xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" mc:Ignorable=\"w14\" " +
                "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:v=\"urn:schemas-microsoft-com:vml\" " +
            "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:rsidR=\"00A35C47\" w14:paraId=\"017B6C57\" w14:editId=\"32F17AD3\" >" +
            "<w:r><mc:AlternateContent>" +
            "<mc:Choice Requires=\"w14\"><w:drawing><v:rect/></w:drawing></mc:Choice>" +
            "<mc:Fallback><w:pict><v:textbox/></w:pict></mc:Fallback>" +
            "</mc:AlternateContent></w:r>" +
            "</w:p>";

            var p = new Paragraph(xml);
            var acb = await Assert.That(p.FirstChild.FirstChild).IsTypeOf<AlternateContent>();

            // Should report error in "Fallback" branch.
            var validator = new OpenXmlValidator(FileFormatVersions.Office2007);
            var errors = validator.Validate(p);
            var error = await Assert.That(errors).HasSingleItem();

            await Assert.That(error.Node).IsSameReferenceAs(acb.LastChild.FirstChild);
        }

        /// <summary>
        /// Validating content under ACB.
        /// </summary>
        [Test]
        public async Task AcbContentValidationTest2010()
        {
            var xml = "<w:p xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" mc:Ignorable=\"w14\" " +
                "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:v=\"urn:schemas-microsoft-com:vml\" " +
            "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:rsidR=\"00A35C47\" w14:paraId=\"017B6C57\" w14:editId=\"32F17AD3\" >" +
            "<w:r><mc:AlternateContent>" +
            "<mc:Choice Requires=\"w14\"><w:drawing><v:rect/></w:drawing></mc:Choice>" +
            "<mc:Fallback><w:pict><v:textbox/></w:pict></mc:Fallback>" +
            "</mc:AlternateContent></w:r>" +
            "</w:p>";

            var p = new Paragraph(xml);
            var acb = await Assert.That(p.FirstChild.FirstChild).IsTypeOf<AlternateContent>();

            // Should report error in the "Choice" branch.
            var validator = new OpenXmlValidator(FileFormatVersions.Office2010);
            var errors = validator.Validate(p);
            var error = await Assert.That(errors).HasSingleItem();

            await Assert.That(error.Node).IsSameReferenceAs(acb.FirstChild.FirstChild);
        }
    }
}
