// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using static OfficeOpenXml.Tests.TestAssets;

namespace OfficeOpenXml.Tests.TimeLine;

public class TimeLineTest
{
    [Test]
    public async Task TimeLineEditAttributes()
    {
        using var ms = GetStream(Generated.Timeline, true);

        var testEntities = new TestEntities(ms);
        testEntities.EditAttributes(ms);
        await testEntities.VerifyEditedAttribute(ms);

        testEntities.DeleteTimelineStyle(ms);
        await testEntities.VerifyDeletedTimelineStyle(ms);

        testEntities.AddTimelineStyle(ms);
        await testEntities.VerifyAddedTimelineStyle(ms);
    }
}
