// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Wordprocessing;
using ConstStr = OfficeOpenXml.Tests.ContentControl.ConstantStrings;
using W15 = OfficeOpenXml.Office2013.Word;

namespace OfficeOpenXml.Tests.ContentControl;

public static class EditElement
{
    internal static void EditContentControlElements(Stream stream)
    {
        using var package = WordprocessingDocument.Open(stream, true);
        foreach (var tag in package.MainDocumentPart!.Document!.Descendants<Tag>())
        {
            SdtBlock sdtBlock;

            switch (tag.Val!.Value)
            {
                // Tag is "Test1.1.1"
                // Edit run style(value="PlaceholderText") element is remove
                case ConstStr.TestTagStrings.TagContent01:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    sdtBlock.SdtContentBlock!.Descendants<RunStyle>().First(_ => _.Val == ConstStr.RunStyleValues.Placeholder).Remove();
                    sdtBlock.SdtContentBlock.Descendants<Text>().First().Text = ConstStr.TestStrings.ContentControlString2;

                    break;

                // Tag is "Test1.1.2"
                // Edit run style(value="PlaceholderText") element is append child
                case ConstStr.TestTagStrings.TagContent02:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    var runStyle = new RunStyle
                    {
                        Val = ConstStr.RunStyleValues.Placeholder
                    };
                    sdtBlock.SdtContentBlock!.Descendants<Run>().First().RunProperties!.AppendChild(runStyle);

                    sdtBlock.SdtContentBlock.Descendants<Text>().First().Text = ConstStr.TestStrings.ContentControlString1;

                    break;

                // Tag is "Test1.2.1"
                // Edit Appearance element in attribute. It's value "Tag"
                case ConstStr.TestTagStrings.TagContent03:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    SetAppearance(sdtBlock, W15.SdtAppearance.Tags);

                    break;

                // Tag is "Test1.2.2"
                // Edit Appearance element in attribute. It's value "Hidden"
                case ConstStr.TestTagStrings.TagContent04:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    SetAppearance(sdtBlock, W15.SdtAppearance.Hidden);

                    break;

                // Tag is "Test1.2.3"
                // Edit Appearance element in attribute. It's value "BoundingBox"
                case ConstStr.TestTagStrings.TagContent05:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    SetAppearance(sdtBlock, W15.SdtAppearance.BoundingBox);

                    break;

                // Tag is "Test1.3.1"
                // Edit Color element. The value of its element, make changes or value added.
                case ConstStr.TestTagStrings.TagContent06:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    var color = sdtBlock.SdtProperties!.Descendants<W15.Color>().FirstOrDefault() ??
                                sdtBlock.SdtProperties.AppendChild(new W15.Color());
                    color.Val = ConstStr.TestColorValues.TestColor;

                    break;

                // Tag is "Test1.3.2"
                // Edit Color element. Removes the element.
                case ConstStr.TestTagStrings.TagContent07:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    var colorToRemove = sdtBlock.SdtProperties!.Descendants<W15.Color>().FirstOrDefault();
                    if (colorToRemove is null)
                    {
                        Assert.Fail($"Not found to be edited. Target tag=[{ConstStr.TestTagStrings.TagContent07}].");
                    }
                    else
                    {
                        colorToRemove.Remove();
                    }

                    break;

                // Tag is "Test1.4.3"
                // Edit DoNotAllowInsertDeleteSection element. The value of its element, make changes or value added.
                case ConstStr.TestTagStrings.TagContent10:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    var sdtRepeatedSection = sdtBlock.SdtProperties!.Descendants<W15.SdtRepeatedSection>().FirstOrDefault() ??
                                             sdtBlock.SdtProperties.AppendChild(new W15.SdtRepeatedSection());
                    sdtRepeatedSection.DoNotAllowInsertDeleteSection!.Val!.Value = false;

                    break;

                // Tag is "Test1.4.4"
                // Edit sectionTitle element. The value of its element, make changes or value added.
                case ConstStr.TestTagStrings.TagContent11:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    var sectionTitle = sdtBlock.Descendants<W15.SectionTitle>().FirstOrDefault();
                    if (sectionTitle is null)
                    {
                        Assert.Fail("SectionTitle is not found.");
                    }
                    else
                    {
                        sectionTitle.Val = "TEST_TEST";
                    }

                    break;
            }
        }
    }

    static void SetAppearance(SdtBlock sdtBlock, W15.SdtAppearance value)
    {
        var appearance = sdtBlock.SdtProperties!.Descendants<W15.Appearance>().FirstOrDefault() ??
                         sdtBlock.SdtProperties.AppendChild(new W15.Appearance());
        appearance.Val = value;
    }
}
