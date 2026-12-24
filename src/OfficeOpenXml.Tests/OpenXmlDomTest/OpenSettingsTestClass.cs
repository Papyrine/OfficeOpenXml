// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using DocumentFormat.OpenXml.Packaging;
using static DocumentFormat.OpenXml.Tests.TestAssets;

namespace DocumentFormat.OpenXml.Tests
{
    public class OpenSettingsTestClass : OpenXmlDomTestBase
    {
        [Test]
        [Arguments(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, int.MinValue)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessAllParts, int.MinValue)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessAllParts, -1)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, -1)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessAllParts, 0)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, 0)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessAllParts, 3)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, 3)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessAllParts, 5)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, 5)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessAllParts, 6)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, 6)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessAllParts, 7)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, 7)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessAllParts, int.MaxValue)]
        [Arguments(MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly, int.MaxValue)]
        public void OpenWithInvalidFileFormatTest(MarkupCompatibilityProcessMode mode, int format)
        {
            using (var file = OpenFile(TestDataStorage.V2FxTestFiles.Bvt.Complex2005_12rtm, false))
            {
                var invalidSettings = new OpenSettings()
                {
                    MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(mode, (FileFormatVersions)format),
                };

                Assert.ThrowsExactly<ArgumentException>(() =>
                {
                    using (var package = file.Open(false, invalidSettings))
                    {
                    }
                });
            }
        }

        [Test]
        [Arguments(MarkupCompatibilityProcessMode.NoProcess, int.MinValue)]
        [Arguments(MarkupCompatibilityProcessMode.NoProcess, -1)]
        [Arguments(MarkupCompatibilityProcessMode.NoProcess, 0)]
        [Arguments(MarkupCompatibilityProcessMode.NoProcess, 3)]
        [Arguments(MarkupCompatibilityProcessMode.NoProcess, 5)]
        [Arguments(MarkupCompatibilityProcessMode.NoProcess, 6)]
        [Arguments(MarkupCompatibilityProcessMode.NoProcess, 7)]
        [Arguments(MarkupCompatibilityProcessMode.NoProcess, int.MaxValue)]
        public async Task OpenWithFileFormatVersionsDefaultValue(MarkupCompatibilityProcessMode mode, int format)
        {
            using (var file = OpenFile(TestDataStorage.V2FxTestFiles.Bvt.Complex2005_12rtm, false))
            {
                var invalidSettings = new OpenSettings()
                {
                    MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(mode, (FileFormatVersions)format),
                };

                using (var package = file.Open(false, invalidSettings))
                {
                    await Assert.That(package).IsNotNull();
                }
            }
        }
    }
}
