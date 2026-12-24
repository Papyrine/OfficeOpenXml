// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using W15 = DocumentFormat.OpenXml.Office2013.Word;

namespace DocumentFormat.OpenXml.Tests.CommentExPeople
{
    public class TestEntities
    {
        private readonly string verifyAuthor = "Masaki Tamura (Pasona Tech)";
        private readonly string verifyProviderId = "AD";
        private readonly string verifyUserId = "S-1-5-21-2146773085-903363285-719344707-1318535";
        private readonly string editAuthor = "Dan Ito";
        private readonly string editProviderId = "LDAP";
        private readonly string editUserId = "S-1-5-21-2146773085-903363285-719344707-75298";

        /// <summary>
        /// Reading of People part element.
        /// </summary>
        internal async Task ReadElements(Stream stream)
        {
            using (var package = WordprocessingDocument.Open(stream, true))
            {
                var peoplePart = package.MainDocumentPart.WordprocessingPeoplePart;
                var person = peoplePart.People.Descendants<W15.Person>().First();
                var presenceInfo = person.Descendants<W15.PresenceInfo>().First();

                await Assert.That(person.Author.Value).IsEqualTo(verifyAuthor);
                await Assert.That(presenceInfo.ProviderId.Value).IsEqualTo(verifyProviderId);
                await Assert.That(presenceInfo.UserId.Value).IsEqualTo(verifyUserId);
            }
        }

        /// <summary>
        /// Editing of People part element.
        /// </summary>
        internal void EditElements(Stream stream)
        {
            using (var package = WordprocessingDocument.Open(stream, true))
            {
                var peoplePart = package.MainDocumentPart.WordprocessingPeoplePart;
                var person = peoplePart.People.Descendants<W15.Person>().First();
                var presenceInfo = person.Descendants<W15.PresenceInfo>().First();

                person.Author.Value = editAuthor;
                presenceInfo.ProviderId.Value = editProviderId;
                presenceInfo.UserId.Value = editUserId;

                Console.WriteLine("PresenceInfo in PeoplePart is updated");
            }
        }

        /// <summary>
        /// Verifying of People part element.
        /// </summary>
        internal async Task VerifyElements(Stream stream)
        {
            using (var package = WordprocessingDocument.Open(stream, false))
            {
                var peoplePart = package.MainDocumentPart.WordprocessingPeoplePart;
                var person = peoplePart.People.Descendants<W15.Person>().First();
                var presenceInfo = peoplePart.RootElement.Descendants<W15.PresenceInfo>().First();

                await Assert.That(person.Author.Value).IsEqualTo(editAuthor);
                await Assert.That(presenceInfo.ProviderId.Value).IsEqualTo(editProviderId);
                await Assert.That(presenceInfo.UserId.Value).IsEqualTo(editUserId);
            }
        }
    }
}
