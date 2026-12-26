// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using BenchmarkDotNet.Attributes;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Spreadsheet;

namespace OfficeOpenXml.Benchmarks;

public class EqualityBenchmark
{
    const string fontXml = "<x:font xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><x:sz val=\"11\" /><x:name val=\"Calibri\" /><x:family val=\"2\" /><x:scheme val=\"minor\" /></x:font>";

    readonly IEqualityComparer<OpenXmlElement> defaultEqualityComparer = OpenXmlElementComparers.Default;
    readonly IEqualityComparer<OpenXmlElement> skipPrefixComparer = OpenXmlElementComparers.Create(new()
    {
        SkipPrefixComparison = true
    });

    OpenXmlElement largeElement = null!;
    OpenXmlElement largeElement2 = null!;

    OpenXmlElement smallElementUnParsed = null!;
    OpenXmlElement smallElement2UnParsed = null!;

    OpenXmlElement smallElementParsed = null!;
    OpenXmlElement smallElement2Parsed = null!;

    [GlobalSetup]
    public void Setup()
    {
        var rand = new Random(1234567);

        var textBody = new TextBody();
        var textBody2 = new TextBody();
        for (var i = 0; i < 200; i++)
        {
            var paragraph = new Paragraph();
            var paragraph2 = new Paragraph();
            for (var j = 0; j < 100; j++)
            {
                var txt = new string('a', rand.Next(0, 10));
                paragraph.AppendChild(new Drawing.Run
                {
                    Text = new(txt)
                });
                paragraph2.AppendChild(new Drawing.Run
                {
                    Text = new(txt)
                });

                paragraph.AppendChild(new Drawing.Field
                {
                    Id = new(txt)
                });
                paragraph2.AppendChild(new Drawing.Field
                {
                    Id = new(txt)
                });
            }

            textBody.AppendChild(paragraph);
            textBody2.AppendChild(paragraph2);
        }

        largeElement = textBody;
        largeElement2 = textBody2;

        smallElementUnParsed = new Font(fontXml);
        smallElement2UnParsed = new Font(fontXml);

        smallElementParsed = new Font(fontXml);
        smallElementParsed.MakeSureParsed();

        smallElement2Parsed = new Font(fontXml);
        smallElement2Parsed.MakeSureParsed();
    }

    [Benchmark]
    public bool OuterXmlLargeElement() => largeElement.OuterXml.Equals(largeElement2.OuterXml);

    [Benchmark]
    public bool EqualsLargeElement() => defaultEqualityComparer.Equals(largeElement, largeElement2);

    [Benchmark]
    public bool EqualsLargeElementSkipPrefix() => skipPrefixComparer.Equals(largeElement, largeElement2);

    [Benchmark]
    public bool UnparsedOuterXml() => smallElementUnParsed.OuterXml.Equals(smallElement2UnParsed.OuterXml);

    [Benchmark]
    public bool UnparsedEquals() => defaultEqualityComparer.Equals(smallElementUnParsed, smallElement2UnParsed);

    [Benchmark]
    public bool SmallOuterXml() => smallElementParsed.OuterXml.Equals(smallElement2Parsed.OuterXml);

    [Benchmark]
    public bool SmallEquals() => defaultEqualityComparer.Equals(smallElementParsed, smallElement2Parsed);

    [Benchmark]
    public bool SmallEqualsSkipPrefix() => skipPrefixComparer.Equals(smallElementParsed, smallElement2Parsed);
}
