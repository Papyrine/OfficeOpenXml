// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using DocumentFormat.OpenXml.Tests.PivotClass;

namespace DocumentFormat.OpenXml.Tests.Pivot
{
    public class PivotTest
    {
        [Test]
        public async Task PivotConnection01EditElement()
        {
            using (var stream = new MemoryStream())
            {
                ConnectionGeneratedDocument.CreatePackage(stream);

                var connectionTestEntities = new ConnectionTestEntities(stream);

                connectionTestEntities.EditElement(stream);
                await connectionTestEntities.VerifyElement(stream);
            }
        }

        [Test]
        public async Task PivotConnection03DeleteElement()
        {
            using (var stream = new MemoryStream())
            {
                ConnectionGeneratedDocument.CreatePackage(stream);

                var connectionTestEntities = new ConnectionTestEntities(stream);

                connectionTestEntities.DeleteElement(stream);
                await connectionTestEntities.VerifyDeletedElement(stream);
            }
        }

        [Test]
        public async Task PivotConnection03AddElement()
        {
            using (var stream = new MemoryStream())
            {
                ConnectionGeneratedDocument.CreatePackage(stream);

                var connectionTestEntities = new ConnectionTestEntities(stream);

                connectionTestEntities.AddElement(stream);
                await connectionTestEntities.VerifyAddedElement(stream);
            }
        }
    }
}
