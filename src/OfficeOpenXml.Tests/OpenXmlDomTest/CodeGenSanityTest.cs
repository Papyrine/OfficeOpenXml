// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using static DocumentFormat.OpenXml.Tests.TestAssets;
using Dr = DocumentFormat.OpenXml.Drawing;

namespace DocumentFormat.OpenXml.Tests
{
    public class CodeGenSanityTest : OpenXmlDomTestBase
    {
        [Test]
        public async Task ThemeAsPartRootClassTest()
        {
            using (var stream = GetStream(TestDataStorage.V2FxTestFiles.Bvt.Complex2005_12rtm))
            using (var package = WordprocessingDocument.Open(stream, false))
            {
                var themePart = package.MainDocumentPart.ThemePart;
                var themeFromPart = themePart.Theme;
                var theme = BuildRootElementFromPart(themePart, RootElementConstructors.OuterXml);
                var xThemeFromFile = ConvertToXElement(themePart, themeFromPart);
                var xThemeInMemory = theme.ToXElement();

                await Assert.That(xThemeInMemory.Compare(xThemeFromFile)).IsTrue();
                await Assert.That(themeFromPart.Name.HasValue).IsTrue();
                await Assert.That(themeFromPart.Name.Value).IsEqualTo("Office Theme");

                var hClone = themeFromPart.CloneNode(false) as Dr.Theme;

                foreach (var ao in themeFromPart.GetAttributes())
                {
                    var ac = hClone.GetAttribute(ao.LocalName, ao.NamespaceUri);

                    await Assert.That(ao.Value).IsEqualTo(ac.Value);
                }

                var dClone = themeFromPart.CloneNode(true) as Dr.Theme;

                await Assert.That(xThemeFromFile.Compare(dClone.ToXElement())).IsTrue();
                await Assert.That(theme.LocalName).IsEqualTo("theme");
                await Assert.That(themePart.Theme.ThemePart).IsSameReferenceAs(themePart);
            }
        }

        [Test]
        public async Task ThemeAsClassWithFixedOrderChildTest()
        {
            using (var stream = GetStream(TestDataStorage.V2FxTestFiles.Bvt.Complex2005_12rtm))
            using (var package = WordprocessingDocument.Open(stream, false))
            {
                var themePart = package.MainDocumentPart.ThemePart;
                var theme = BuildRootElementFromPart(themePart, RootElementConstructors.DefaultConstructor);
                var xThemeFromFile = ConvertToXElement(themePart, theme);
                var xTheme = ConvertToXElement(themePart, theme);

                // doc.ExtraColorSchemeList;
                var ecsl = theme.ExtraColorSchemeList;
                await Assert.That(ecsl).IsNotNull();
                var xecsl = xTheme.Element(ecsl.GetXName());
                await Assert.That(xecsl.Compare(ecsl.ToXElement())).IsTrue();

                // doc.ObjectDefaults;
                var od = theme.ObjectDefaults;
                await Assert.That(od).IsNotNull();
                var xod = xTheme.Element(od.GetXName());
                await Assert.That(xod.Compare(od.ToXElement())).IsTrue();

                // doc.ThemeElements;
                var te = theme.ThemeElements;
                await Assert.That(te).IsNotNull();
                var xte = xTheme.Element(te.GetXName());
                await Assert.That(xte.Compare(te.ToXElement())).IsTrue();
            }
        }

        [Test]
        public async Task ColorAsLeafElementTest()
        {
            using (var stream = GetStream(TestDataStorage.V2FxTestFiles.Bvt.Complex2005_12rtm))
            using (var package = WordprocessingDocument.Open(stream, false))
            {
                var mainPart = package.MainDocumentPart;
                var doc = mainPart.Document;
                var colors = doc.Descendants<Color>();

                foreach (var color in colors)
                {
                    await Assert.That(color).IsNotNull();
                    await Assert.That(color.ChildElements).IsEmpty();

                    var xColor = ConvertToXElement(mainPart, color);
                    var hClone = color.CloneNode(false).ToXElement();
                    var dClone = color.CloneNode(true).ToXElement();

                    await Assert.That(xColor.Compare(hClone)).IsTrue();
                    await Assert.That(hClone.Compare(dClone)).IsTrue();
                    await Assert.That(color.LocalName).IsEqualTo("color");
                }
            }
        }

        [Test]
        public async Task FieldCodeAsLeafTextElement()
        {
            using (var stream = GetStream(TestDataStorage.V2FxTestFiles.Bvt.Complex2005_12rtm))
            using (var package = WordprocessingDocument.Open(stream, false))
            {
                var mainPart = package.MainDocumentPart;
                var doc = mainPart.Document;
                var xDoc = ConvertToXElement(mainPart, doc);
                var fields = doc.Descendants<FieldCode>();

                foreach (var field in fields)
                {
                    await Assert.That(field).IsNotNull();

                    var xField = ConvertToXElement(mainPart, field);

                    await Assert.That(xField.Value).IsEqualTo(field.Text);
                    await Assert.That(field.ChildElements).IsEmpty();

                    var hClone = field.CloneNode(false).ToXElement();
                    var dClone = field.CloneNode(true).ToXElement();

                    await Assert.That(xField.Compare(hClone)).IsTrue();
                    await Assert.That(hClone.Compare(dClone)).IsTrue();
                    await Assert.That(field.LocalName).IsEqualTo("instrText");
                }
            }
        }

        [Test]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.AllSlidesConverterSc)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.AllSlidesConverterTc)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.AutoShapes_2D_Default_styles)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.AutoShapes_2D_Reflection)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.AutoShapes_2D_Shadow)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.AutoShapes_2D_Soft_Edges)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.AutoShapes_3D_Bevel_Circle_Shadow)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.AutoShapes_3D_Bevel_Circle_Soft_Edges)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.AutoShapes_3D_Bevel_Circle)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.AutoShapes_3D_Bevel_Riblet_Reflection)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.AutoShapes_3D_Rotation_Parallel)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.Block_hyperlink_crash)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.Chart_2D_Animation_Box_In_One_Object)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.Chart_2D_Animation_Box_In_By_Element)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.Chart_2D_Animation_Fly_In_One_Object)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.Chart_2D_Animation_Fly_In_By_Category)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.Chart_2D)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.Chart_3D_Animation_Box_In_One_Object)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.Chart_3D_Animation_Box_Out_One_Object)]
        [Arguments(TestDataStorage.V2FxTestFiles.Presentation.Chart_3D_Animation_Fly_In_One_Object)]
        public async Task Bug225919_MitigateNamespaceIssue(string testfile)
        {
            using (var stream = GetStream(testfile, true))
            using (var package = PresentationDocument.Open(stream, true))
            {
                var parts = package.DescendantParts().Where(p => p.IsReflectable())
                    .OrderBy(p => p.Uri.ToString())
                    .ToList();

                foreach (var part in parts)
                {
                    await Assert.That(part.RootElement).IsNotNull();

                    part.RootElement.Save();
                }
            }
        }

        private enum RootElementConstructors
        {
            DefaultConstructor,
            IEnumerable,
            Params,
            OuterXml,
        }

        private Dr.Theme BuildRootElementFromPart(ThemePart part, RootElementConstructors buildWay)
        {
            Dr.Theme root = null;
            switch (buildWay)
            {
                case RootElementConstructors.DefaultConstructor:
                    root = new Dr.Theme();
                    root.Load(part);
                    break;
                case RootElementConstructors.IEnumerable:
                    root = new Dr.Theme(part.Theme.Elements().AsEnumerable());
                    break;
                case RootElementConstructors.Params:
                    root = new Dr.Theme(part.Theme.Elements().ToArray());
                    break;
                case RootElementConstructors.OuterXml:
                    root = new Dr.Theme(part.Theme.OuterXml);
                    break;
            }

            return root;
        }
    }
}
