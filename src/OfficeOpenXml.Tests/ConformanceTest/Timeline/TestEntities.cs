// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Office2013.Excel;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Spreadsheet;

namespace OfficeOpenXml.Tests.TimeLine;

public class TestEntities
{
    // TimeLine names
    const string tileLine01 = "DeliveryDate 10";
    const string tileLine02 = "DeliveryDate 11";
    const string tileLine03 = "Date";
    const string tileLine04 = "Date 1";
    const string tileLine05 = "DeliveryDate 8";
    const string tileLine06 = "DeliveryDate 9";
    const string tileLine07 = "DeliveryDate 6";
    const string tileLine08 = "DeliveryDate 7";
    const string tileLine09 = "DeliveryDate 16";
    const string tileLine10 = "DeliveryDate 17";
    const string tileLine11 = "DeliveryDate 4";
    const string tileLine12 = "DeliveryDate 5";
    const string tileLine13 = "DeliveryDate 14";
    const string tileLine14 = "DeliveryDate 15";
    const string tileLine15 = "DeliveryDate";
    const string tileLine16 = "DeliveryDate 1";
    const string tileLine17 = "DeliveryDate 2";
    const string tileLine18 = "DeliveryDate 3";
    const string tileLine19 = "DeliveryDate 12";
    const string tileLine20 = "DeliveryDate 13";

    // TimeLine Style Names
    const string timelineStyleName2 = "TimeSlicerStyleLight2";
    const string timelineStyleName3 = "TimeSlicerStyleLight3";

    /// <summary>
    /// URI attribute value of PresentationExtension.(Parent of TimelineStyles element)
    /// </summary>
    readonly string stylesheetExtensionUri;

    public TestEntities(Stream stream)
    {
        using (var package = SpreadsheetDocument.Open(stream, false))
        {
            // Get Extension Uri value
            var timelineStyles = package.WorkbookPart.WorkbookStylesPart.Stylesheet.StylesheetExtensionList.Descendants<TimelineStyles>().Single();
            var stylesheetExtension = (StylesheetExtension)timelineStyles.Parent;

            stylesheetExtensionUri = stylesheetExtension.Uri;

            SyncAssert.True(stylesheetExtensionUri is not null, "The timeline styles extension has no URI");
        }
    }

    /// <summary>
    /// Edit TimeLine attributes
    /// </summary>
    public void EditAttributes(Stream stream)
    {
        using (var package = SpreadsheetDocument.Open(stream, true))
        {
            // ShowTimeLevel
            GetTimeLine(package.WorkbookPart, tileLine01).ShowTimeLevel = true;
            GetTimeLine(package.WorkbookPart, tileLine02).ShowTimeLevel = false;

            // Cache
            GetTimeLine(package.WorkbookPart, tileLine03).Cache = "NativeTimeline_Date";
            GetTimeLine(package.WorkbookPart, tileLine04).Cache = "NativeTimeline_DeliveryDate";

            // ShowSelectionLabel
            GetTimeLine(package.WorkbookPart, tileLine05).ShowSelectionLabel = true;
            GetTimeLine(package.WorkbookPart, tileLine06).ShowSelectionLabel = false;

            // ShowHeader
            GetTimeLine(package.WorkbookPart, tileLine07).ShowHeader = true;
            GetTimeLine(package.WorkbookPart, tileLine08).ShowHeader = false;

            // Style
            GetTimeLine(package.WorkbookPart, tileLine09).Style = "TimeSlicerStyleLight2";
            GetTimeLine(package.WorkbookPart, tileLine10).Style = null;

            // Caption
            GetTimeLine(package.WorkbookPart, tileLine11).Caption = null;
            GetTimeLine(package.WorkbookPart, tileLine12).Caption = "0123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890123456789";

            // ScrollPosition
            GetTimeLine(package.WorkbookPart, tileLine13).ScrollPosition = DateTime.Parse("1900-01-01");
            GetTimeLine(package.WorkbookPart, tileLine14).ScrollPosition = DateTime.Parse("2010-12-31");

            // Level
            GetTimeLine(package.WorkbookPart, tileLine15).Level.Value = 0U;
            GetTimeLine(package.WorkbookPart, tileLine16).Level.Value = 1U;
            GetTimeLine(package.WorkbookPart, tileLine17).Level.Value = 2U;
            GetTimeLine(package.WorkbookPart, tileLine18).Level.Value = 3U;

            // ShowHorizontalScrollbar
            GetTimeLine(package.WorkbookPart, tileLine19).ShowHorizontalScrollbar = true;
            GetTimeLine(package.WorkbookPart, tileLine20).ShowHorizontalScrollbar = false;

            // DefaultTimelineStyle attribute in TimelineStyle element
            var timelineStyles = package.WorkbookPart.WorkbookStylesPart.Stylesheet.StylesheetExtensionList.Descendants<TimelineStyles>().Single();
            timelineStyles.DefaultTimelineStyle.Value = timelineStyleName2;
        }
    }

    /// <summary>
    /// Verify the TileLine attributes value.
    /// </summary>
    public async Task VerifyEditedAttribute(Stream stream)
    {
        using (var package = SpreadsheetDocument.Open(stream, false))
        {
            // verify ShowTimeLevel
            await Assert.That((bool)GetTimeLine(package.WorkbookPart, tileLine01).ShowTimeLevel).IsTrue();
            await Assert.That((bool)GetTimeLine(package.WorkbookPart, tileLine02).ShowTimeLevel).IsFalse();

            // Verify Cache
            await Assert.That((string)GetTimeLine(package.WorkbookPart, tileLine03).Cache).IsEqualTo("NativeTimeline_Date");
            await Assert.That((string)GetTimeLine(package.WorkbookPart, tileLine04).Cache).IsEqualTo("NativeTimeline_DeliveryDate");

            // Verify ShowSelectionLabel
            await Assert.That((bool)GetTimeLine(package.WorkbookPart, tileLine05).ShowSelectionLabel).IsTrue();
            await Assert.That((bool)GetTimeLine(package.WorkbookPart, tileLine06).ShowSelectionLabel).IsFalse();

            // Verify ShowHeader
            await Assert.That((bool)GetTimeLine(package.WorkbookPart, tileLine07).ShowHeader).IsTrue();
            await Assert.That((bool)GetTimeLine(package.WorkbookPart, tileLine08).ShowHeader).IsFalse();

            // Verify Style
            await Assert.That((string)GetTimeLine(package.WorkbookPart, tileLine09).Style).IsEqualTo("TimeSlicerStyleLight2");
            await Assert.That(GetTimeLine(package.WorkbookPart, tileLine10).Style).IsNull();

            // Verify Caption
            await Assert.That(GetTimeLine(package.WorkbookPart, tileLine11).Caption).IsNull();
            await Assert.That((string)GetTimeLine(package.WorkbookPart, tileLine12).Caption).IsEqualTo("0123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890123456789");

            // Verify ScrollPosition
            await Assert.That(GetTimeLine(package.WorkbookPart, tileLine13).ScrollPosition.Value).IsEqualTo(DateTime.Parse("1900-01-01"));
            await Assert.That(GetTimeLine(package.WorkbookPart, tileLine14).ScrollPosition.Value).IsEqualTo(DateTime.Parse("2010-12-31"));

            // Verify Level
            await Assert.That(GetTimeLine(package.WorkbookPart, tileLine15).Level.Value).IsEqualTo(0U);
            await Assert.That(GetTimeLine(package.WorkbookPart, tileLine16).Level.Value).IsEqualTo(1U);
            await Assert.That(GetTimeLine(package.WorkbookPart, tileLine17).Level.Value).IsEqualTo(2U);
            await Assert.That(GetTimeLine(package.WorkbookPart, tileLine18).Level.Value).IsEqualTo(3U);

            // Verify ShowHorizontalScrollbar
            await Assert.That((bool)GetTimeLine(package.WorkbookPart, tileLine19).ShowHorizontalScrollbar).IsTrue();
            await Assert.That((bool)GetTimeLine(package.WorkbookPart, tileLine20).ShowHorizontalScrollbar).IsFalse();

            // Verify DefaultTimelineStyle attribute in TimelineStyle element
            var timelineStyles = package.WorkbookPart.WorkbookStylesPart.Stylesheet.StylesheetExtensionList.Descendants<TimelineStyles>().Single();
            await Assert.That((string)timelineStyles.DefaultTimelineStyle).IsEqualTo(timelineStyleName2);
        }
    }

    /// <summary>
    /// Delete TimelineStyles element
    /// </summary>
    public void DeleteTimelineStyle(Stream stream)
    {
        // Delete TimelineStyle
        using (var package = SpreadsheetDocument.Open(stream, true))
        {
            var timelineStyles = package.WorkbookPart.WorkbookStylesPart.Stylesheet.StylesheetExtensionList.Descendants<TimelineStyles>().Single();
            var stylesheetExtension = (StylesheetExtension)timelineStyles.Parent;

            timelineStyles.Remove();
            stylesheetExtension.Remove();
        }
    }

    /// <summary>
    /// Verify TimelineStyles element Deleted.
    /// </summary>
    public async Task VerifyDeletedTimelineStyle(Stream stream)
    {
        // Verify TimelineStyle Deleted
        using (var package = SpreadsheetDocument.Open(stream, false))
        {
            var stylesheetExtensions = package.WorkbookPart.WorkbookStylesPart.Stylesheet.StylesheetExtensionList.Descendants<StylesheetExtension>().Where(e => e.Uri == stylesheetExtensionUri);
            await Assert.That(stylesheetExtensions).IsEmpty();

            var timelineStyles = package.WorkbookPart.WorkbookStylesPart.Stylesheet.StylesheetExtensionList.Descendants<TimelineStyles>();
            await Assert.That(timelineStyles).IsEmpty();
        }
    }

    /// <summary>
    /// Append TimelineStyle element.
    /// </summary>
    public void AddTimelineStyle(Stream stream)
    {
        // Add TimelineStyle
        using (var package = SpreadsheetDocument.Open(stream, true))
        {
            var stylesheetExtension = new StylesheetExtension
            {
                Uri = stylesheetExtensionUri
            };
            stylesheetExtension.AppendChild(new TimelineStyles
            {
                DefaultTimelineStyle = timelineStyleName3
            });
            package.WorkbookPart.WorkbookStylesPart.Stylesheet.StylesheetExtensionList.AppendChild<StylesheetExtension>(stylesheetExtension);
        }
    }

    /// <summary>
    /// Verify TimelineStyle Added.
    /// </summary>
    public async Task VerifyAddedTimelineStyle(Stream stream)
    {
        // Verify TimelineStyle added
        using (var package = SpreadsheetDocument.Open(stream, false))
        {
            var stylesheetExtensions = package.WorkbookPart.WorkbookStylesPart.Stylesheet.StylesheetExtensionList.Descendants<StylesheetExtension>().Where(e => e.Uri == stylesheetExtensionUri);
            await Assert.That(stylesheetExtensions).IsNotEmpty();

            var timelineStyles = package.WorkbookPart.WorkbookStylesPart.Stylesheet.StylesheetExtensionList.Descendants<TimelineStyles>().Single();
            await Assert.That(timelineStyles.DefaultTimelineStyle.Value).IsEqualTo(timelineStyleName3);
        }
    }

    /// <summary>
    /// Retrieved by specifying a name from WorkbookPart to Timeline.
    /// </summary>
    /// <param name="workbookPart">Including Timeline in WorkbookPart</param>
    /// <param name="slicerName">Timeline name</param>
    /// <returns>Timeline name match Timeline</returns>
    Timeline GetTimeLine(WorkbookPart workbookPart, string tileLineName)
    {
        foreach (var worksheetPart in workbookPart.WorksheetParts)
        {
            foreach (var timeLinePart in worksheetPart.TimeLineParts)
            {
                foreach (Timeline timeline in timeLinePart.Timelines)
                {
                    if (timeline.Name == tileLineName)
                    {
                        return timeline;
                    }
                }
            }
        }

        return null;
    }
}
