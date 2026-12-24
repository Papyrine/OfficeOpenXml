// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using BenchmarkDotNet.Attributes;
using OfficeOpenXml.Drawing;
using OfficeOpenXml.Spreadsheet;

namespace OfficeOpenXml.Benchmarks
{
    public class EqualityBenchmark
    {
        const string FontXml = "<x:font xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><x:sz val=\"11\" /><x:name val=\"Calibri\" /><x:family val=\"2\" /><x:scheme val=\"minor\" /></x:font>";

        readonly IEqualityComparer<OpenXmlElement> _defaultEqualityComparer = OpenXmlElementComparers.Default;
        readonly IEqualityComparer<OpenXmlElement> _skipPrefixComparer = OpenXmlElementComparers.Create(new OpenXmlElementEqualityOptions
        {
            SkipPrefixComparison = true
        });

        OpenXmlElement _largeElement;
        OpenXmlElement _largeElement2;

        OpenXmlElement _smallElementUnParsed;
        OpenXmlElement _smallElement2UnParsed;

        OpenXmlElement _smallElementParsed;
        OpenXmlElement _smallElement2Parsed;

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
                        Text = new Drawing.Text(txt)
                    });
                    paragraph2.AppendChild(new Drawing.Run
                    {
                        Text = new Drawing.Text(txt)
                    });

                    paragraph.AppendChild(new Drawing.Field
                    {
                        Id = new StringValue(txt)
                    });
                    paragraph2.AppendChild(new Drawing.Field
                    {
                        Id = new StringValue(txt)
                    });
                }

                textBody.AppendChild(paragraph);
                textBody2.AppendChild(paragraph2);
            }

            _largeElement = textBody;
            _largeElement2 = textBody2;

            _smallElementUnParsed = new Font(FontXml);
            _smallElement2UnParsed = new Font(FontXml);

            _smallElementParsed = new Font(FontXml);
            _smallElementParsed.MakeSureParsed();

            _smallElement2Parsed = new Font(FontXml);
            _smallElement2Parsed.MakeSureParsed();
        }

        [Benchmark]
        public bool OuterXmlLargeElement() => _largeElement.OuterXml.Equals(_largeElement2.OuterXml);

        [Benchmark]
        public bool EqualsLargeElement() => _defaultEqualityComparer.Equals(_largeElement, _largeElement2);

        [Benchmark]
        public bool EqualsLargeElementSkipPrefix() => _skipPrefixComparer.Equals(_largeElement, _largeElement2);

        [Benchmark]
        public bool UnparsedOuterXml() => _smallElementUnParsed.OuterXml.Equals(_smallElement2UnParsed.OuterXml);

        [Benchmark]
        public bool UnparsedEquals() => _defaultEqualityComparer.Equals(_smallElementUnParsed, _smallElement2UnParsed);

        [Benchmark]
        public bool SmallOuterXml() => _smallElementParsed.OuterXml.Equals(_smallElement2Parsed.OuterXml);

        [Benchmark]
        public bool SmallEquals() => _defaultEqualityComparer.Equals(_smallElementParsed, _smallElement2Parsed);

        [Benchmark]
        public bool SmallEqualsSkipPrefix() => _skipPrefixComparer.Equals(_smallElementParsed, _smallElement2Parsed);
    }
}
