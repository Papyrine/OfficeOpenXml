// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Packaging;

namespace DocumentFormat.OpenXml.Packaging.Tests
{
    public class PartUriHelperTests
    {
        [MethodDataSource(nameof(GetUniquePartData))]
        [Test]
        public async Task GetUniquePartUriTest(string contentType, string parentUri, string targetUri, string expectedOnce, string expectedTwice)
        {
            var helper = new PartUriHelper();

            var unique = helper.EnsureUniquePartUri(contentType, new Uri(parentUri, UriKind.Relative), new Uri(targetUri, UriKind.Relative));
            await Assert.That(unique).IsEqualTo(new Uri(expectedOnce, UriKind.Relative));

            var unique2 = helper.EnsureUniquePartUri(contentType, new Uri(parentUri, UriKind.Relative), new Uri(targetUri, UriKind.Relative));
            await Assert.That(unique2).IsEqualTo(new Uri(expectedTwice, UriKind.Relative));
        }

        [MethodDataSource(nameof(GetUniquePartData))]
        [Test]
        public async Task GetUniquePartUri5Arg(string contentType, string parentUri, string targetUri, string expectedOnce, string expectedTwice)
        {
            var helper = new PartUriHelper();
            var unique1 = helper.CreatePartUri(
                contentType,
                PackUriHelper.ResolvePartUri(new Uri(parentUri, UriKind.Relative), new Uri(targetUri, UriKind.Relative)),
                ".",
                Path.GetFileNameWithoutExtension(targetUri),
                Path.GetExtension(targetUri),
                forceUnique: true);

            await Assert.That(unique1).IsEqualTo(new Uri(expectedOnce, UriKind.Relative));

            var unique2 = helper.CreatePartUri(
                contentType,
                PackUriHelper.ResolvePartUri(new Uri(parentUri, UriKind.Relative), new Uri(targetUri, UriKind.Relative)),
                ".",
                Path.GetFileNameWithoutExtension(targetUri),
                Path.GetExtension(targetUri),
                forceUnique: true);

            await Assert.That(unique2).IsEqualTo(new Uri(expectedTwice, UriKind.Relative));
        }

        [MethodDataSource(nameof(GetUniquePartData))]
        [Test]
        public async Task ReserveUriTest(string contentType, string parentUri, string targetUri, string expected, string expected2)
        {
            // We don't use this in the test, but it comes as part of the shared data set and parameter usage is enforced
            await Assert.That(expected).IsNotNull();

            var helper = new PartUriHelper();
            var partUri = PackUriHelper.ResolvePartUri(new Uri(parentUri, UriKind.Relative), new Uri(targetUri, UriKind.Relative));

            helper.ReserveUri(contentType, partUri);

            var unique = helper.CreatePartUri(contentType, partUri, ".", Path.GetFileNameWithoutExtension(targetUri), Path.GetExtension(targetUri), forceUnique: true);

            await Assert.That(unique).IsEqualTo(new Uri(expected2, UriKind.Relative));
        }

        public static IEnumerable<(string ContentType, string ParentUri, string TargetUri, string ExpectedOnce, string ExpectedTwice)> GetUniquePartData()
        {
            yield return ("unknown", "/", "/target", "/target", "/target2");
            yield return ("unknown", "/something", "/target", "/target", "/target2");
            yield return ("application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml", "/target", "target", "/target1", "/target2");
            yield return ("application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml", "/target", "target.ext", "/target1.ext", "/target2.ext");
        }
    }
}
