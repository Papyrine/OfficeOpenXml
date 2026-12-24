// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Packaging;
using OfficeOpenXml.Tests.PresetTransitionClass;
using P15 = OfficeOpenXml.Office2013.PowerPoint;

namespace OfficeOpenXml.Tests.PresetTransition
{
    public class PresetTransitionTest :
        ConformanceTestBase<GeneratedDocument, PresentationDocument, P15.PresetTransition>
    {
        const string OriginalPresetTransition = "pageCurlDouble";
        const string ModifiedPresetTransition = "pageCurlSingle";

        #region Test Methods

        /// <summary>
        /// Document Read/Write Test for PresetTransition
        /// </summary>
        [Test]
        public async Task PresetTransitionReadWriteTest() => await SimpleReadWriteTest(
                async (e) =>
                {
                    await Assert.That(e.Preset.Value).IsEqualTo(OriginalPresetTransition);
                    await Assert.That(e.InvX.Value).IsTrue();
                    await Assert.That(e.InvY).IsNull();
                },
                (e) =>
                {
                    e.Preset.Value = ModifiedPresetTransition;
                    e.InvX = new BooleanValue(false);
                    e.InvY = new BooleanValue(true);
                },
                async (e) =>
                {
                    await Assert.That(e.Preset.Value).IsEqualTo(ModifiedPresetTransition);
                    await Assert.That(e.InvX.Value).IsFalse();
                    await Assert.That(e.InvY.Value).IsTrue();
                });
        #endregion
    }
}
