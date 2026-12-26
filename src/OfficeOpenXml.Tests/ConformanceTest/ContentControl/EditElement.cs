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
            W15.SdtRepeatedSection sdtRepeatedSection;

            switch (tag.Val!.Value)
            {
                // Tag is "Test1.1.1"
                // Edit run style(value="PlaceholderText") element is remove
                case ConstStr.TestTagStrings.TagContent01:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    sdtBlock.SdtContentBlock!.Descendants<RunStyle>().First(e => e.Val == ConstStr.RunStyleValues.Placeholder).Remove();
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

                    if (!sdtBlock.SdtProperties!.Descendants<W15.Appearance>().Any())
                    {
                        var appearance = new W15.Appearance
                        {
                            Val = W15.SdtAppearance.Tags
                        };

                        sdtBlock.SdtProperties.AppendChild(appearance);
                    }
                    else
                    {
                        sdtBlock.SdtProperties.Descendants<W15.Appearance>().First().Val!.Value = W15.SdtAppearance.Tags;
                    }

                    break;

                // Tag is "Test1.2.2"
                // Edit Appearance element in attribute. It's value "Hidden"
                case ConstStr.TestTagStrings.TagContent04:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    if (!sdtBlock.SdtProperties!.Descendants<W15.Appearance>().Any())
                    {
                        var appearance = new W15.Appearance
                        {
                            Val = W15.SdtAppearance.Hidden
                        };

                        sdtBlock.SdtProperties.AppendChild(appearance);
                    }
                    else
                    {
                        sdtBlock.SdtProperties.Descendants<W15.Appearance>().First().Val!.Value = W15.SdtAppearance.Hidden;
                    }

                    break;

                // Tag is "Test1.2.3"
                // Edit Appearance element in attribute. It's value "BoundingBox"
                case ConstStr.TestTagStrings.TagContent05:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    if (!sdtBlock.SdtProperties!.Descendants<W15.Appearance>().Any())
                    {
                        var appearance = new W15.Appearance
                        {
                            Val = W15.SdtAppearance.BoundingBox
                        };

                        sdtBlock.SdtProperties.AppendChild(appearance);
                    }
                    else
                    {
                        sdtBlock.SdtProperties.Descendants<W15.Appearance>().First().Val!.Value = W15.SdtAppearance.BoundingBox;
                    }

                    break;

                // Tag is "Test1.3.1"
                // Edit Color element. The value of its element, make changes or value added.
                case ConstStr.TestTagStrings.TagContent06:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    if (!sdtBlock.SdtProperties!.Descendants<W15.Color>().Any())
                    {
                        var color = new W15.Color
                        {
                            Val = ConstStr.TestColorValues.TestColor
                        };

                        sdtBlock.SdtProperties.AppendChild(color);
                    }
                    else
                    {
                        var color = sdtBlock.SdtProperties.Descendants<W15.Color>().First();
                        color.Val = ConstStr.TestColorValues.TestColor;
                    }

                    break;

                // Tag is "Test1.3.2"
                // Edit Color element. Removes the element.
                case ConstStr.TestTagStrings.TagContent07:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    if (sdtBlock.SdtProperties!.Descendants<W15.Color>().Any())
                    {
                        sdtBlock.SdtProperties.Descendants<W15.Color>().First().Remove();
                    }
                    else
                    {
                        Assert.Fail($"Not found to be edited. Target tag=[{ConstStr.TestTagStrings.TagContent07}].");
                    }

                    break;

                // Tag is "Test1.4.3"
                // Edit DoNotAllowInsertDeleteSection element. The value of its element, make changes or value added.
                case ConstStr.TestTagStrings.TagContent10:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    if (sdtBlock.SdtProperties!.Descendants<W15.SdtRepeatedSection>().Any())
                    {
                        sdtRepeatedSection = sdtBlock.SdtProperties.Descendants<W15.SdtRepeatedSection>().First();
                        sdtRepeatedSection.DoNotAllowInsertDeleteSection!.Val!.Value = false;
                    }
                    else
                    {
                        sdtRepeatedSection = new();
                        sdtRepeatedSection.DoNotAllowInsertDeleteSection!.Val!.Value = false;
                        sdtBlock.SdtProperties.AppendChild(sdtRepeatedSection);
                    }

                    break;

                // Tag is "Test1.4.4"
                // Edit sectionTitle element. The value of its element, make changes or value added.
                case ConstStr.TestTagStrings.TagContent11:
                    sdtBlock = tag.Ancestors<SdtBlock>().First();

                    var sectionTitles = sdtBlock.Descendants<W15.SectionTitle>();
                    if (sectionTitles.Any())
                    {
                        sectionTitles.First().Val = "TEST_TEST";
                    }
                    else
                    {
                        Assert.Fail("SectionTitle is not found.");
                    }

                    break;
            }
        }
    }
}
