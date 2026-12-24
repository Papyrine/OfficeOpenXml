// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using DocumentFormat.OpenXml.Features;

namespace DocumentFormat.OpenXml.Packaging.Tests
{
    public class PartExtensionProviderTests
    {
        [Test]
        public async Task SetsAppropriateComparer()
        {
            var provider = new PartExtensionProvider();

            await Assert.That(StringComparer.Ordinal).IsSameReferenceAs(provider.Comparer);
        }

        [Test]
        public void RegisterNullChecks()
        {
            var provider = new PartExtensionProvider();

            Assert.ThrowsExactly<ArgumentNullException>("contentType", () => provider.Register(null, null));
            Assert.ThrowsExactly<ArgumentNullException>("extension", () => provider.Register(string.Empty, null));
        }

        [Test]
        public async Task AddContentTypeTwice()
        {
            const string ContentType = "contentType";
            const string PartExtension = "partExtensions";

            var provider = (IPartExtensionFeature)new PartExtensionProvider();

            await Assert.That(provider.TryGetExtension(ContentType, out _)).IsFalse();
            provider.Register(ContentType, PartExtension);
            await Assert.That(provider.TryGetExtension(ContentType, out var existing1)).IsTrue();
            await Assert.That(existing1).IsEqualTo(PartExtension);

            provider.Register(ContentType, PartExtension);
            await Assert.That(provider.TryGetExtension(ContentType, out var existing2)).IsTrue();
            await Assert.That(existing2).IsEqualTo(PartExtension);
        }

        [Test]
        public async Task ReplaceContentType()
        {
            const string ContentType = "contentType";
            const string PartExtension1 = "partExtensions1";
            const string PartExtension2 = "partExtensions2";

            var provider = (IPartExtensionFeature)new PartExtensionProvider();

            await Assert.That(provider.TryGetExtension(ContentType, out _)).IsFalse();
            provider.Register(ContentType, PartExtension1);
            await Assert.That(provider.TryGetExtension(ContentType, out var existing1)).IsTrue();
            await Assert.That(existing1).IsEqualTo(PartExtension1);

            provider.Register(ContentType, PartExtension2);
            await Assert.That(provider.TryGetExtension(ContentType, out var existing2)).IsTrue();
            await Assert.That(existing2).IsEqualTo(PartExtension2);
        }
    }
}
