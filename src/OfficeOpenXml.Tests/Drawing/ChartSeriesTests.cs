using OfficeOpenXml.Drawing.Charts;
using Chart2013 = OfficeOpenXml.Office2013.Drawing.Chart;

/// <summary>
/// The standard only has picture options for the series of bars and areas, and c:bubble3D for those of bubbles. The schema
/// files have them for more.
/// </summary>
/// <remarks>
/// https://github.com/dotnet/Open-XML-SDK/issues/1769
/// </remarks>
public class ChartSeriesTests
{
    const string pictureOptions = "pictureOptions";
    const string bubbles = "bubble3D";

    [Test]
    [Arguments(typeof(LineChartSeries), pictureOptions)]
    [Arguments(typeof(PieChartSeries), pictureOptions)]
    [Arguments(typeof(RadarChartSeries), pictureOptions)]
    [Arguments(typeof(BubbleChartSeries), pictureOptions)]
    [Arguments(typeof(SurfaceChartSeries), pictureOptions)]
    [Arguments(typeof(SurfaceChartSeries), bubbles)]
    [Arguments(typeof(Chart2013.LineChartSeries), pictureOptions)]
    [Arguments(typeof(Chart2013.PieChartSeries), pictureOptions)]
    [Arguments(typeof(Chart2013.RadarChartSeries), pictureOptions)]
    [Arguments(typeof(Chart2013.BubbleChartSeries), pictureOptions)]
    [Arguments(typeof(Chart2013.SurfaceChartSeries), pictureOptions)]
    [Arguments(typeof(Chart2013.SurfaceChartSeries), bubbles)]
    public async Task ElementsThatOfficeRemovedAreInvalidButKept(Type type, string name)
    {
        var series = Read(type, name);

        await Assert.That(series.LastChild).IsTypeOf<OpenXmlUnknownElement>();
        await Assert.That(series.LastChild!.LocalName).IsEqualTo(name);
        await Assert.That(series.LastChild.GetAttributes().Single().Value).IsEqualTo("1");
        await Assert.That(Validate(series)).IsEquivalentTo(["Sch_InvalidElementContentExpectingComplex"]);
    }

    [Test]
    [Arguments(typeof(BarChartSeries), pictureOptions, typeof(PictureOptions))]
    [Arguments(typeof(AreaChartSeries), pictureOptions, typeof(PictureOptions))]
    [Arguments(typeof(BubbleChartSeries), bubbles, typeof(Bubble3D))]
    [Arguments(typeof(Chart2013.BarChartSeries), pictureOptions, typeof(PictureOptions))]
    [Arguments(typeof(Chart2013.AreaChartSeries), pictureOptions, typeof(PictureOptions))]
    [Arguments(typeof(Chart2013.BubbleChartSeries), bubbles, typeof(Bubble3D))]
    public async Task OtherSeriesStillHaveThem(Type type, string name, Type expected)
    {
        var series = Read(type, name);

        await Assert.That(series.LastChild!.GetType()).IsEqualTo(expected);
        await Assert.That(series.LastChild.GetAttributes().Single().Value).IsEqualTo("1");
    }

    static OpenXmlCompositeElement Read(Type type, string name)
    {
        var series = (OpenXmlCompositeElement) Activator.CreateInstance(type)!;
        series.Append(new OfficeOpenXml.Drawing.Charts.Index {Val = 0}, new Order {Val = 0});
        series.InnerXml += $"""<c:{name} val="1" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" />""";
        return series;
    }

    static List<string> Validate(OpenXmlElement element) =>
        [.. new OpenXmlValidator(FileFormatVersions.Office2013).Validate(element).Select(_ => _.Id!)];
}
