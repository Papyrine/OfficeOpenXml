// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using DocumentFormat.OpenXml.Tests.TimelineClass;

namespace DocumentFormat.OpenXml.Tests.TimeLine
{
    public class TimeLineTest
    {
        [Test]
        public async Task TimeLineEditAttributes()
        {
            using (var ms = new MemoryStream())
            {
                GeneratedDocument.CreatePackage(ms);

                var testEntities = new TestEntities(ms);
                testEntities.EditAttributes(ms);
                await testEntities.VerifyEditedAttribute(ms);

                testEntities.DeleteTimelineStyle(ms);
                await testEntities.VerifyDeletedTimelineStyle(ms);

                testEntities.AddTimelineStyle(ms);
                await testEntities.VerifyAddedTimelineStyle(ms);
            }
        }
    }
}
