// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using static OfficeOpenXml.Tests.TestAssets;
using P15 = OfficeOpenXml.Office2013.PowerPoint;

namespace OfficeOpenXml.Tests.PresetTransition;

public class PresetTransitionTest :
    ConformanceTestBase<PresentationDocument, P15.PresetTransition>
{
    const string originalPresetTransition = "pageCurlDouble";
    const string modifiedPresetTransition = "pageCurlSingle";

    #region Test Methods

    /// <summary>
    /// Document Read/Write Test for PresetTransition
    /// </summary>
    [Test]
    public Task PresetTransitionReadWriteTest() => SimpleReadWriteTest(
        Generated.PresetTransition,
        async e =>
        {
            await Assert.That(e.Preset!.Value).IsEqualTo(originalPresetTransition);
            await Assert.That(e.InvX!.Value).IsTrue();
            await Assert.That(e.InvY).IsNull();
        },
        e =>
        {
            e.Preset!.Value = modifiedPresetTransition;
            e.InvX = new(false);
            e.InvY = new(true);
        },
        async e =>
        {
            await Assert.That(e.Preset!.Value).IsEqualTo(modifiedPresetTransition);
            await Assert.That(e.InvX!.Value).IsFalse();
            await Assert.That(e.InvY!.Value).IsTrue();
        });
    #endregion
}
