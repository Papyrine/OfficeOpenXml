// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System.Collections.Generic;
using System.IO;
using DocumentFormat.OpenXml.Packaging;

namespace DocumentFormat.OpenXml.Features.Tests
{
    public class PackageEventsTests
    {
        [Test]
        public async Task PackageEventCalledOnClose()
        {
            var events = new List<EventType>();

            using (var ms = new MemoryStream())
            using (var package = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
            {
                package.AddPackageEventsFeature();
                package.Features.Get<IPackageEventsFeature>()!.Change += a => events.Add(a.Type);
            }

            await Assert.That(events).Count().IsEqualTo(2);
            await Assert.That(events[0]).IsEqualTo(EventType.Closing);
            await Assert.That(events[1]).IsEqualTo(EventType.Closed);
        }

        [Test]
        public async Task PartIdentifiedOpening()
        {
            var events = new List<EventType>();

            using (var ms = new MemoryStream())
            using (var package = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
            {
                package.AddPartEventsFeature();

                var creating = default(OpenXmlPart);
                var created = default(OpenXmlPart);
                var removing = default(OpenXmlPart);
                var removed = default(OpenXmlPart);
                var deleting = default(OpenXmlPart);
                var deleted = default(OpenXmlPart);

                package.Features.Get<IPartEventsFeature>()!.Change += a =>
                {
                    events.Add(a.Type);

                    switch (a.Type)
                    {
                        case EventType.Creating:
                            creating = a.Argument;
                            break;
                        case EventType.Created:
                            created = a.Argument;
                            break;
                        case EventType.Removed:
                            removed = a.Argument;
                            break;
                        case EventType.Removing:
                            removing = a.Argument;
                            break;
                        case EventType.Deleting:
                            deleting = a.Argument;
                            break;
                        case EventType.Deleted:
                            deleted = a.Argument;
                            break;
                    }
                };

                var doc = package.AddMainDocumentPart();

                await Assert.That(creating).IsSameReferenceAs(doc);
                await Assert.That(created).IsSameReferenceAs(doc);
                await Assert.That(removed).IsNull();
                await Assert.That(removing).IsNull();

                package.DeletePart(doc);

                await Assert.That(removed).IsSameReferenceAs(doc);
                await Assert.That(removing).IsSameReferenceAs(doc);
                await Assert.That(deleted).IsSameReferenceAs(doc);
                await Assert.That(deleting).IsSameReferenceAs(doc);
            }

            await Assert.That(events).Count().IsEqualTo(6);
            await Assert.That(events[0]).IsEqualTo(EventType.Creating);
            await Assert.That(events[1]).IsEqualTo(EventType.Created);
            await Assert.That(events[2]).IsEqualTo(EventType.Deleting);
            await Assert.That(events[3]).IsEqualTo(EventType.Removing);
            await Assert.That(events[4]).IsEqualTo(EventType.Removed);
            await Assert.That(events[5]).IsEqualTo(EventType.Deleted);
        }
    }
}
