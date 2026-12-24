// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Linq;

using static DocumentFormat.OpenXml.Tests.TestAssets;

namespace DocumentFormat.OpenXml.Tests
{
    public class OpenXmlRootElementTestClass
    {
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Wordprocessing.Complex1NOR)]
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SharedWorkbook)]
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SheetViewsFSB)]
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.SST)]
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.Styles)]
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Spreadsheet.Table)]
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInallatoncepptx)]
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charsAnimationFlyInbyletterpptx)]
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withExtrusion_200charspptx)]
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withShadow_100charsAnimationFlyInallatoncepptx)]
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withShadow_100charsAnimationFlyInbyletterpptx)]
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withShadow_100charspptx)]
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withShadow_200charsAnimationFlyInallatoncepptx)]
        [Arguments(TestDataStorage.V2FxTestFiles.AsSources.Presentation.Text_withShadow_200charspptx)]
        [Test]
        public async Task PartRootElementFactoryTest(string path)
        {
            using (var file = OpenFile(path, false))
            using (var package = file.Open(false))
            {
                var parts = package.DescendantParts()
                    .Where(p => p.IsReflectable());

                foreach (var part in parts)
                {
                    var root = part.RootElement();

                    await Assert.That(root).IsNotNull();
                    await Assert.That(part.GetType().Name).IsNotNull();
                    await Assert.That(part.Uri).IsNotNull();
                    await Assert.That(root.GetFullName()).IsNotNull();
                }
            }
        }
    }
}
