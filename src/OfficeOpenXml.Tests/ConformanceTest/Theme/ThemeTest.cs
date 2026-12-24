// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Tests.ThemeClass;

namespace DocumentFormat.OpenXml.Tests.Theme
{
    public class ThemeTest
    {
        [Test]
        public async Task Theme01EditAttribute()
        {
            using (var stream = new MemoryStream())
            {
                GeneratedDocument.CreatePackage(stream);

                // Adding ThemeId
                using (var doc = PresentationDocument.Open(stream, true))
                {
                    doc.PresentationPart.SlideMasterParts.First().ThemePart.Theme.ThemeId = new StringValue("TEST");
                }

                var testEntities = new TestEntities();
                testEntities.EditAttribute(stream);
                await testEntities.VerifyAttribute(stream);
            }
        }

        [Test]
        public async Task Theme03DeleteAttribute()
        {
            using (var stream = new MemoryStream())
            {
                GeneratedDocument.CreatePackage(stream);

                var testEntities = new TestEntities();
                testEntities.DeletAttribute(stream);
                await testEntities.VerifyDeletedAttribute(stream);

                testEntities.AddAttribute(stream);
                await testEntities.VerifyAddedAttribute(stream);
            }
        }
    }
}
