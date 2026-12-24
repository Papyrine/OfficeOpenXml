using Samples;

// Publishing only checks code that can be reached from here
if (args.Length != 6)
{
    Console.WriteLine("Usage: <new file> <docx> <xlsx> <pptx> <png> <svg>");
    return;
}

var newFile = args[0];
var word = args[1];
var spreadsheet = args[2];
var presentation = args[3];
var png = args[4];
var svg = args[5];

ThreadedCommentSample.Create($"{newFile}.xlsx");
SunburstChartSample.CreatePresentation($"{newFile}.pptx");
DocumentTaskSample.AddDocumentTask(word);
NamedSheetViewSample.InsertNamedSheetView(spreadsheet);
RichDataSample.InsertRichData(spreadsheet);
AnimatedModel3DSample.InsertAnimatedModel3D(presentation, png, png);

// These are only here to be compiled. The Svg package draws with System.Drawing, which throws when it runs with AOT
SvgSample.AddSvg(presentation, svg);
using (var stream = File.Open(presentation, FileMode.Open, FileAccess.ReadWrite))
{
    SvgLinqToXmlSample.AddSvg(stream, svg, 0.5);
}

using (var stream = File.Open(presentation, FileMode.Open, FileAccess.ReadWrite))
{
    SvgStronglyTypedSample.AddSvg(stream, svg, 0.5);
}
