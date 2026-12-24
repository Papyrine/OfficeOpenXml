// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using BenchmarkDotNet.Attributes;
using OfficeOpenXml.Wordprocessing;

namespace OfficeOpenXml.Benchmarks;

/// <summary>
/// Benchmarks <see cref="OpenXmlElement.CloneNode(bool)"/> across several representative element
/// shapes — leaf text, formatted run, simple paragraph, paragraph with properties, and a wider
/// body. Loop-driven docx renderers (e.g. Parchment) call <c>CloneNode(true)</c> once per loop
/// iteration so each iteration's allocation profile dominates the render's GC cost.
/// </summary>
public class CloneNodeTests
{
    Text text = null!;
    Run runWithFormatting = null!;
    Paragraph simpleParagraph = null!;
    Paragraph formattedParagraph = null!;
    Body bodyOfTen = null!;
    Body bodyOfHundred = null!;

    [GlobalSetup]
    public void Setup()
    {
        text = new("Hello world");

        runWithFormatting = new(
            new RunProperties(
                new RunFonts
                {
                    Ascii = "Calibri"
                },
                new FontSize
                {
                    Val = "22"
                },
                new Bold()),
            new Text("Some formatted text"));

        simpleParagraph = new(
            new Run(new Text("First run")),
            new Run(new Text(" second run")),
            new Run(new Text(" third run")));

        formattedParagraph = new(
            new ParagraphProperties(
                new ParagraphStyleId
                {
                    Val = "Normal"
                },
                new Justification
                {
                    Val = JustificationValues.Left
                },
                new SpacingBetweenLines
                {
                    Before = "0",
                    After = "200"
                }),
            new Run(
                new RunProperties(new Bold()),
                new Text("Bold lead-in")),
            new Run(new Text(" body text continues")),
            new Run(
                new RunProperties(new Italic()),
                new Text(" italic tail")));

        bodyOfTen = BuildBody(10);
        bodyOfHundred = BuildBody(100);
    }

    [Benchmark]
    public OpenXmlElement Text_Shallow() => text.CloneNode(false);

    [Benchmark]
    public OpenXmlElement Text_Deep() => text.CloneNode(true);

    [Benchmark]
    public OpenXmlElement Run_Shallow() => runWithFormatting.CloneNode(false);

    [Benchmark]
    public OpenXmlElement Run_Deep() => runWithFormatting.CloneNode(true);

    [Benchmark]
    public OpenXmlElement Paragraph_Simple_Deep() => simpleParagraph.CloneNode(true);

    [Benchmark]
    public OpenXmlElement Paragraph_Formatted_Deep() => formattedParagraph.CloneNode(true);

    [Benchmark]
    public OpenXmlElement Body_TenParagraphs_Deep() => bodyOfTen.CloneNode(true);

    [Benchmark]
    public OpenXmlElement Body_HundredParagraphs_Deep() => bodyOfHundred.CloneNode(true);

    static Body BuildBody(int paragraphCount)
    {
        var body = new Body();
        for (var i = 0; i < paragraphCount; i++)
        {
            body.AppendChild(new Paragraph(
                new ParagraphProperties(
                    new ParagraphStyleId
                    {
                        Val = "Normal"
                    }),
                new Run(
                    new RunProperties(
                        new RunFonts
                        {
                            Ascii = "Calibri"
                        }),
                    new Text($"Paragraph {i} text content"))));
        }

        return body;
    }
}
