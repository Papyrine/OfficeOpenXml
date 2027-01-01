using A = OfficeOpenXml.Drawing;
using C = OfficeOpenXml.Drawing.Charts;

/// <summary>
/// States what a chart leaves out, for a chart that moves between a document of Office 2007 and a
/// newer one.
/// </summary>
/// <remarks>
/// Office 2007 doesn't write an element that turns something on or off when it is off. The schema
/// says that it is on, and newer versions follow that. They look at the version in the properties of
/// the document to tell which is meant. So in a newer document, a chart of Office 2007 would lose its
/// axes, because nothing says that they aren't deleted.
/// </remarks>
static class ChartDefaults
{
    internal static bool IsOffice2007(OpenXmlPackage package) =>
        package
            .GetPartsOfType<ExtendedFilePropertiesPart>()
            .FirstOrDefault()?
            .Properties?
            .ApplicationVersion?
            .Text
            .StartsWith("12.", StringComparison.Ordinal) == true;

    internal static void State(C.ChartSpace chart, bool isOffice2007)
    {
        foreach (var element in chart.Descendants().Prepend(chart).ToList())
        {
            if (element is not OpenXmlCompositeElement container)
            {
                continue;
            }

            foreach (var omitted in Omissible(container))
            {
                omitted.Val = !isOffice2007;
                Add(container, omitted);
            }

            switch (container)
            {
                case C.ValueAxis or C.CategoryAxis or C.DateAxis or C.SeriesAxis:
                    Add(
                        container,
                        new C.MajorTickMark
                        {
                            Val = isOffice2007 ? C.TickMarkValues.Outside : C.TickMarkValues.Cross
                        });
                    Add(
                        container,
                        new C.MinorTickMark
                        {
                            Val = isOffice2007 ? C.TickMarkValues.None : C.TickMarkValues.Cross
                        });
                    break;
                case C.View3D:
                    Add(
                        container,
                        new C.RotateX
                        {
                            Val = (sbyte) (isOffice2007 ? 15 : 0)
                        });
                    Add(
                        container,
                        new C.RotateY
                        {
                            Val = (ushort) (isOffice2007 && !chart.Descendants<C.Pie3DChart>().Any() ? 20 : 0)
                        });
                    break;
            }
        }

        if (chart.GetFirstChild<C.Chart>() is not { } content)
        {
            return;
        }

        Add(
            content,
            new C.DisplayBlanksAs
            {
                Val = isOffice2007 ? C.DisplayBlanksAsValues.Gap : C.DisplayBlanksAsValues.Zero
            });
        if (content.Title is { } title)
        {
            StateSize(title, isOffice2007 ? 1800 : 1000);
        }
    }

    static void Add(OpenXmlCompositeElement container, OpenXmlElement child)
    {
        if (container.ChildElements.All(_ => _.GetType() != child.GetType()))
        {
            container.AddChild(child, throwOnError: false);
        }
    }

    static C.BooleanType[] Omissible(OpenXmlCompositeElement container) =>
        container switch
        {
            C.ChartSpace => [new C.RoundedCorners()],
            C.Chart => [new C.AutoTitleDeleted(), new C.PlotVisibleOnly(), new C.ShowDataLabelsOverMaximum()],
            C.Title or C.Legend => [new C.Overlay()],
            C.View3D => [new C.RightAngleAxes()],
            C.LineChart => [new C.VaryColors(), new C.ShowMarker(), new C.Smooth()],
            // The schema also allows c:bubble3D here, but Word takes a document with it for corrupt.
            C.BubbleChart => [new C.VaryColors(), new C.ShowNegativeBubbles()],
            C.SurfaceChart or C.Surface3DChart => [new C.Wireframe()],
            C.AreaChart or
                C.Area3DChart or
                C.BarChart or
                C.Bar3DChart or
                C.DoughnutChart or
                C.Line3DChart or
                C.OfPieChart or
                C.PieChart or
                C.Pie3DChart or
                C.RadarChart or
                C.ScatterChart => [new C.VaryColors()],
            C.LineChartSeries or C.ScatterChartSeries => [new C.Smooth()],
            C.BarChartSeries => [new C.InvertIfNegative()],
            C.BubbleChartSeries or C.DataPoint => [new C.InvertIfNegative(), new C.Bubble3D()],
            C.ValueAxis or C.SeriesAxis => [new C.Delete()],
            C.DateAxis => [new C.Delete(), new C.AutoLabeled()],
            C.CategoryAxis => [new C.Delete(), new C.AutoLabeled(), new C.NoMultiLevelLabels()],
            C.DataTable =>
            [
                new C.ShowHorizontalBorder(),
                new C.ShowVerticalBorder(),
                new C.ShowOutlineBorder(),
                new C.ShowKeys()
            ],
            C.Trendline => [new C.DisplayRSquaredValue(), new C.DisplayEquation()],
            C.ErrorBars => [new C.NoEndCap()],
            // Deleted labels can't say what they show.
            C.DataLabels or C.DataLabel when container.GetFirstChild<C.Delete>() == null =>
            [
                new C.ShowLegendKey(),
                new C.ShowValue(),
                new C.ShowCategoryName(),
                new C.ShowSeriesName(),
                new C.ShowPercent(),
                new C.ShowBubbleSize(),
                .. container is C.DataLabels ? [new C.ShowLeaderLines()] : Array.Empty<C.BooleanType>()
            ],
            _ => []
        };

    // The title is large in Office 2007, and has the size of the other text in newer versions.
    static void StateSize(C.Title title, int size)
    {
        var paragraphs = title
            .GetFirstChild<C.ChartText>()?
            .RichText?
            .Elements<A.Paragraph>()
            .ToList();
        if (paragraphs == null)
        {
            var properties = title.TextProperties ??= new(new A.BodyProperties(), new A.ListStyle());
            if (properties.GetFirstChild<A.Paragraph>() is not { } paragraph)
            {
                paragraph = properties.AppendChild(new A.Paragraph());
            }

            paragraphs = [paragraph];
        }

        foreach (var paragraph in paragraphs)
        {
            var properties = paragraph.ParagraphProperties ??= new();
            var defaults = properties.GetFirstChild<A.DefaultRunProperties>();
            if (defaults == null)
            {
                defaults = new();
                properties.AddChild(defaults);
            }

            defaults.FontSize ??= size;
            defaults.Bold ??= true;
        }
    }
}
