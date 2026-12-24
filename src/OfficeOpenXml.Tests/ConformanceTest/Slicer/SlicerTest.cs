// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using DocumentFormat.OpenXml.Tests.SlicerClass;

namespace DocumentFormat.OpenXml.Tests.Slicer
{
    public class SlicerTest
    {
        [Test]
        public async Task Slicer01EditElement()
        {
            using (var stream = new MemoryStream())
            {
                GeneratedDocument.CreatePackage(stream);

                var testEntities = new TestEntities();
                testEntities.EditElements(stream);
                await testEntities.VerifyElements(stream);
            }
        }
    }
}
