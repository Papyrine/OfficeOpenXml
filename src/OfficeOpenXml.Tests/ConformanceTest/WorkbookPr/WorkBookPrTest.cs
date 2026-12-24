// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Tests.WorkBookPrClass;

namespace OfficeOpenXml.Tests.WorkBookPr
{
    public class WorkBookPrTest
    {
        [Test]
        public async Task WorkBookPr01EditElement()
        {
            using (var stream = new MemoryStream())
            {
                GeneratedDocument.CreatePackage(stream);

                var testEntities = new TestEntities(stream);

                await testEntities.EditElements(stream);
                await testEntities.VerifyElements(stream);
            }
        }

        [Test]
        public async Task WorkBookPr03DeleteElement()
        {
            using (var stream = new MemoryStream())
            {
                GeneratedDocument.CreatePackage(stream);

                var testEntities = new TestEntities(stream);

                testEntities.DeleteElements(stream);
                await testEntities.VerifyDeleteElements(stream);

                testEntities.AddElement(stream);
                await testEntities.VerifyAddElements(stream);
            }
        }
    }
}
