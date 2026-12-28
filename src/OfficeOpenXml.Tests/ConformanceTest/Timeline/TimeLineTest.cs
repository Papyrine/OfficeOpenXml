// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

public class TimeLineTest
{
    [Test]
    public async Task TimeLineEditAttributes()
    {
        using var ms = GetStream(Generated.Timeline, true);

        var testEntities = new TimeLineTestEntities(ms);
        TimeLineTestEntities.EditAttributes(ms);
        await TimeLineTestEntities.VerifyEditedAttribute(ms);

        TimeLineTestEntities.DeleteTimelineStyle(ms);
        await testEntities.VerifyDeletedTimelineStyle(ms);

        testEntities.AddTimelineStyle(ms);
        await testEntities.VerifyAddedTimelineStyle(ms);
    }
}
