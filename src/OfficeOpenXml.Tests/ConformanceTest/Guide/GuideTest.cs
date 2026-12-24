// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Tests.GuideClass;

namespace OfficeOpenXml.Tests.GuideTest
{
    public class GuideTest
    {
        [Test]
        public async Task Guide01EditElement()
        {
            using (var stream = new MemoryStream())
            {
                GeneratedDocument.CreatePackage(stream);
                var testEntities = new TestEntities(stream);

                testEntities.EditElement(stream);
                await testEntities.VerifyElement(stream);
            }
        }

        [Test]
        public async Task Guide03DeleteAddElement()
        {
            using (var stream = new MemoryStream())
            {
                GeneratedDocument.CreatePackage(stream);
                var testEntities = new TestEntities(stream);

                testEntities.DeleteElement(stream);
                await testEntities.VerifyDeletedElement(stream);

                testEntities.AddElement(stream);
                await testEntities.VerifyAddedElemenet(stream);
            }
        }
    }
}
