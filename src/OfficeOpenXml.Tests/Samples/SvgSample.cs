// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Drawing.Imaging;
using OfficeOpenXml.Office2019.Drawing.SVG;
using OfficeOpenXml.Packaging;
using Svg;
using A = OfficeOpenXml.Drawing;
using P = OfficeOpenXml.Presentation;

namespace Samples;

/// <summary>
/// Adds an SVG to the first slide of a presentation. The Svg package makes a PNG of it, which only works on Windows.
/// </summary>
public static class SvgSample
{
    #region AddSvg

    public static void AddSvg(string presentationPath, string svgPath)
    {
        using var document = PresentationDocument.Open(presentationPath, true);
        var presentationPart = document.PresentationPart;
        var slideId = presentationPart.Presentation.SlideIdList.Elements<P.SlideId>().First();
        var slidePart = (SlidePart) presentationPart.GetPartById(slideId.RelationshipId);

        // PowerPoint shows the PNG where it can't show the SVG
        var pngPart = slidePart.AddImagePart(ImagePartType.Png);
        using (var bitmap = SvgDocument.Open(svgPath).Draw())
        using (var png = new MemoryStream())
        {
            bitmap.Save(png, ImageFormat.Png);
            png.Position = 0;
            pngPart.FeedData(png);
        }

        var svgPart = slidePart.AddImagePart(ImagePartType.Svg);
        using (var svg = File.OpenRead(svgPath))
        {
            svgPart.FeedData(svg);
        }

        var shapes = slidePart.Slide.CommonSlideData.ShapeTree;
        var nextId = shapes.Descendants<P.NonVisualDrawingProperties>().Max(_ => _.Id.Value) + 1;
        shapes.AppendChild(
            new P.Picture(
                new P.NonVisualPictureProperties(
                    new P.NonVisualDrawingProperties
                    {
                        Id = nextId,
                        Name = "Picture 1"
                    },
                    new P.NonVisualPictureDrawingProperties(
                        new A.PictureLocks
                        {
                            NoChangeAspect = true
                        }),
                    new P.ApplicationNonVisualDrawingProperties()),
                new P.BlipFill(
                    new A.Blip(
                        new A.BlipExtensionList(
                            new A.BlipExtension(
                                new SVGBlip
                                {
                                    Embed = slidePart.GetIdOfPart(svgPart)
                                })
                            {
                                // Office looks for the SVG in the extension with this id
                                Uri = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
                            }))
                    {
                        Embed = slidePart.GetIdOfPart(pngPart)
                    },
                    new A.Stretch(new A.FillRectangle())),
                new P.ShapeProperties(
                    new A.Transform2D(
                        new A.Offset
                        {
                            X = 5638800,
                            Y = 2971800
                        },
                        new A.Extents
                        {
                            Cx = 914400,
                            Cy = 914400
                        }),
                    new A.PresetGeometry(new A.AdjustValueList())
                    {
                        Preset = A.ShapeTypeValues.Rectangle
                    })));
    }

    #endregion
}
