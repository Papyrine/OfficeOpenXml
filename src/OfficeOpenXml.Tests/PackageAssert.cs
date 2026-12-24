// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace DocumentFormat.OpenXml.Tests
{
    public static class PackageAssert
    {
        /// <summary>
        /// Asserts that two OpenXmlPackage instances have the same content.
        /// </summary>
        /// <param name="first">The first OpenXmlPackage</param>
        /// <param name="second">The second OpenXmlPackage</param>
        public static async Task Equal(OpenXmlPackage first, OpenXmlPackage second) => await Validate(first, second);

        /// <summary>
        /// Asserts that two OpenXmlPackage instances do not have the same content.
        /// </summary>
        /// <param name="first">The first OpenXmlPackage</param>
        /// <param name="second">The second OpenXmlPackage</param>
        public static async Task NotEqual(OpenXmlPackage first, OpenXmlPackage second) => await Assert.ThrowsAsync<TUnit.Assertions.Exceptions.AssertionException>(() => Validate(first, second));

        private static async Task Validate(OpenXmlPackage first, OpenXmlPackage second)
        {
            bool IsXml(OpenXmlPart part) => part.ContentType.EndsWith("xml", StringComparison.OrdinalIgnoreCase);

            byte[] GetBytes(Stream stream)
            {
                using (var ms = new MemoryStream())
                {
                    stream.CopyTo(ms);

                    return ms.ToArray();
                }
            }

            await Assert.That(second.GetAllParts().Count()).IsEqualTo(first.GetAllParts().Count());

            var combined = first.GetAllParts().Zip(second.GetAllParts(), (f, s) => (f, s));

            foreach (var (f, s) in combined)
            {
                await Assert.That(s.GetType()).IsEqualTo(f.GetType());

                if (IsXml(f))
                {
                    await Assert.That(s.GetXmlString()).IsEqualTo(f.GetXmlString());
                }
                else
                {
                    using (var firstStream = f.GetStream())
                    using (var secondStream = s.GetStream())
                    {
                        await Assert.That(GetBytes(secondStream)).IsEquivalentTo(GetBytes(firstStream), CollectionOrdering.Matching);
                    }
                }
            }
        }
    }
}
