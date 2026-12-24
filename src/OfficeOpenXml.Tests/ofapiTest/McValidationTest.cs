// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Validation.Schema;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocumentFormat.OpenXml.Tests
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
            var validator = new DocumentValidator(new ValidationCache(FileFormatVersions.Office2007));
            var element = new Run();
            var acFallback = new AlternateContentFallback();
            var ac = element.AppendChild(new AlternateContent());
            var errors = validator.Validate(ac);

            // Error case: must have one choice, can not have AlternateContent as ID
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors[0].Id).IsEqualTo("Sch_IncompleteContentExpectingComplex");

            ac.AddNamespaceDeclaration("o15", "http://o15.com");

            // ac.NamespaceDeclarations
            ac.AppendChild(new AlternateContentChoice() { Requires = "o15" });
            errors = validator.Validate(ac);
            await Assert.That(errors).IsEmpty();

            ac.AddNamespaceDeclaration("o14", "http://o14.com");
            ac.PrependChild(new AlternateContentChoice() { Requires = "o14" });
            errors = validator.Validate(ac);
            await Assert.That(errors).IsEmpty();

            ac.AppendChild(acFallback);
            errors = validator.Validate(ac);
            await Assert.That(errors).IsEmpty();

            // Error case: should not contains AlternateContent directly as child.
            ac.AppendChild(new AlternateContent());
            errors = validator.Validate(ac);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            ac.RemoveChild(ac.LastChild);

            // Error case: can only contains one Fallback.
            ac.AppendChild(new AlternateContentFallback());
            errors = validator.Validate(ac);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(errors[0].Id).IsEqualTo("Sch_InvalidElementContentExpectingComplex");
            ac.RemoveChild(ac.LastChild);

            ac.RemoveChild(acFallback);

            // Error case: wrong sequence
            ac.PrependChild(acFallback);
            errors = validator.Validate(ac);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(errors[0].Id).IsEqualTo("Sch_IncompleteContentExpectingComplex");
            ac.RemoveChild(acFallback);
            ac.Append(acFallback);

            var langAttribute = new OpenXmlAttribute("xml:lang", "http://www.w3.org/XML/1998/namespace", "en-us");
            ac.SetAttribute(langAttribute);
            errors = validator.Validate(ac);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(errors[0].Id).IsEqualTo("MC_InvalidXmlAttribute");
            await Assert.That(errors[0].Description).IsEqualTo("The AlternateContent element should not have an xml:lang or xml:space attribute.");
            ac.RemoveAttribute(langAttribute.LocalName, langAttribute.NamespaceUri);

            ac.FirstChild.SetAttribute(langAttribute);
            errors = validator.Validate(ac);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors[0].Node).IsSameReferenceAs(ac.FirstChild);
            await Assert.That(errors[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(errors[0].Id).IsEqualTo("MC_InvalidXmlAttribute");
            await Assert.That(errors[0].Description).IsEqualTo("The Choice element should not have an xml:lang or xml:space attribute.");
            ac.FirstChild.RemoveAttribute(langAttribute.LocalName, langAttribute.NamespaceUri);

            ac.LastChild.SetAttribute(langAttribute);
            errors = validator.Validate(ac);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors[0].Node).IsSameReferenceAs(ac.LastChild);
            await Assert.That(errors[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(errors[0].Id).IsEqualTo("MC_InvalidXmlAttribute");
            await Assert.That(errors[0].Description).IsEqualTo("The Fallback element should not have an xml:lang or xml:space attribute.");
            ac.LastChild.RemoveAttribute(langAttribute.LocalName, langAttribute.NamespaceUri);

            var choice1 = ac.FirstChild as AlternateContentChoice;
            choice1.Requires = "o17 o15";
            errors = validator.Validate(ac);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(errors[0].Node).IsSameReferenceAs(choice1);
            await Assert.That(errors[0].Id).IsEqualTo("MC_InvalidRequiresAttribute");
            await Assert.That(errors[0].Description).IsEqualTo("The Requires attribute is invalid - The value 'o17 o15' contains an invalid prefix that is not defined.");

            choice1.Requires = null;
            errors = validator.Validate(ac);
            await Assert.That(errors[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(errors).HasSingleItem();
            await Assert.That(errors[0].Node).IsSameReferenceAs(choice1);
            await Assert.That(errors[0].Id).IsEqualTo("MC_MissedRequiresAttribute");
            await Assert.That(errors[0].Description).IsEqualTo("All Choice elements must have a Requires attribute whose value contains a whitespace delimited list of namespace prefixes.");
        }

        /// <summary>
        /// Test compatibility-rule attributes
        /// </summary>
        [Test]
        public async Task CompatibilityRuleAttributesValidationTest()
        {
            var validator = new DocumentValidator(new ValidationCache(FileFormatVersions.Office2007));
            var element = new Paragraph();
            var run = new Run();

            element.AppendChild(run);

            var result = validator.Validate(element);
            await Assert.That(result).IsEmpty();

            element.AddNamespaceDeclaration("o15", "http://o15.com");
            result = validator.Validate(element);
            await Assert.That(result).IsEmpty();

            run.MCAttributes = new MarkupCompatibilityAttributes();
            run.MCAttributes.Ignorable = "o15";
            result = validator.Validate(element);
            await Assert.That(result).IsEmpty();

            run.AddNamespaceDeclaration("w15", "http://w15.com");
            result = validator.Validate(element);
            await Assert.That(result).IsEmpty();

            run.MCAttributes.Ignorable = "o15 w15";
            result = validator.Validate(element);
            await Assert.That(result).IsEmpty();

            run.MCAttributes.PreserveAttributes = "  o15:id w15:*";
            run.MCAttributes.PreserveElements = "o15:*  w15:*  ";
            run.MCAttributes.ProcessContent = "  o15:newE   w15:newW  ";
            result = validator.Validate(element);
            await Assert.That(result).IsEmpty();

            run.MCAttributes.PreserveElements = "x15:* ";
            result = validator.Validate(element);
            await Assert.That(result).HasSingleItem();
            await Assert.That(result[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(result[0].Id).IsEqualTo("MC_InvalidPreserveElementsAttribute");

            run.MCAttributes.Ignorable = null;
            run.MCAttributes.PreserveAttributes = null;
            run.MCAttributes.PreserveElements = "w15:*";
            run.MCAttributes.ProcessContent = string.Empty;
            result = validator.Validate(element);
            await Assert.That(result).HasSingleItem();
            await Assert.That(result[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(result[0].Id).IsEqualTo("MC_InvalidPreserveElementsAttribute");

            run.MCAttributes.Ignorable = "o15";
            run.MCAttributes.PreserveAttributes = string.Empty;
            run.MCAttributes.PreserveElements = "w15:*";
            result = validator.Validate(element);
            await Assert.That(result).HasSingleItem();
            await Assert.That(result[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(result[0].Id).IsEqualTo("MC_InvalidPreserveElementsAttribute");
            run.MCAttributes.PreserveElements = null;

            run.MCAttributes.ProcessContent = "w14:newW";
            result = validator.Validate(element);
            await Assert.That(result).HasSingleItem();
            await Assert.That(result[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(result[0].Id).IsEqualTo("MC_InvalidProcessContentAttribute");
            run.MCAttributes.ProcessContent = null;

            var spaceAttribute = new OpenXmlAttribute("xml:space", "http://www.w3.org/XML/1998/namespace", "preserve");
            run.MCAttributes.ProcessContent = "o15:newP";
            run.SetAttribute(spaceAttribute);
            result = validator.Validate(element);
            await Assert.That(result).HasSingleItem();
            await Assert.That(result[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(result[0].Id).IsEqualTo("MC_InvalidXmlAttributeWithProcessContent");
            run.MCAttributes.ProcessContent = null;

            run.SetAttribute(new OpenXmlAttribute("o15:id", "http://o15.com", "1"));
            result = validator.Validate(element);
            await Assert.That(result).IsEmpty();

            run.MCAttributes.Ignorable = "o15 w15 x15";
            result = validator.Validate(element);
            await Assert.That(result).HasSingleItem();
            await Assert.That(result[0].ErrorType).IsEqualTo(ValidationErrorType.MarkupCompatibility);
            await Assert.That(result[0].Id).IsEqualTo("MC_InvalidIgnorableAttribute");

            run.MCAttributes.Ignorable = "o15 w15";
            run.SetAttribute(new OpenXmlAttribute("x15:id", "http://x15.com", "1"));
            result = validator.Validate(element);
            await Assert.That(result).HasSingleItem();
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
                pPr = new ParagraphProperties() { WordWrap = new WordWrap() { Val = true } },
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

            ignorableElement.MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "w14test" };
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
                new AlternateContentChoice() { Requires = "w14test" },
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
                pPr = new ParagraphProperties() { WordWrap = new WordWrap() { Val = true } },
                new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- comments -->"),
                run1 = new Run(new Text("Text 1.")),
                run2 = new Run(new Text("Text 2.")));

            p.AddNamespaceDeclaration("w14test", "http://w14.com");

            var ignorableElement = new OpenXmlUnknownElement("w14test", "span", "http://w14.com");
            ignorableElement.MCAttributes = new MarkupCompatibilityAttributes() { Ignorable = "w14test" };
            p.InsertAfter(ignorableElement, pPr);

            var runInAcb = new Run(new Text("Text in ACB."));
            var run2InAcb = new Run(new Text("Text 2 in ACB."));
            var acb = new AlternateContent(
                new AlternateContentChoice() { Requires = "w14test" },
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
