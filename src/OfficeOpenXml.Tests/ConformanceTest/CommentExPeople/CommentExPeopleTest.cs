// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using DocumentFormat.OpenXml.Tests.CommentExPeopleClass;

namespace DocumentFormat.OpenXml.Tests.CommentExPeople
{
    /// <summary>
    /// Test for Comment People part.
    /// </summary>
    public class CommentExPeopleTest
    {
        /// <summary>
        /// Element reading test for "Comment PeoplePart".
        /// </summary>
        [Test]
        public async Task CommentExPeople01ReadElement()
        {
            using (var stream = new MemoryStream())
            {
                var generatedDocument = new GeneratedDocument();
                generatedDocument.CreatePackage(stream);

                var testEntities = new TestEntities();
                await testEntities.ReadElements(stream);
            }
        }

        /// <summary>
        /// Element editing test for "Comment PeoplePart".
        /// </summary>
        [Test]
        public async Task CommentExPeople02EditElement()
        {
            using (var stream = new MemoryStream())
            {
                var generatedDocument = new GeneratedDocument();
                generatedDocument.CreatePackage(stream);

                var testEntities = new TestEntities();
                testEntities.EditElements(stream);
                await testEntities.VerifyElements(stream);
            }
        }
    }
}
