// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

#if NETFRAMEWORK

namespace DocumentFormat.OpenXml.Framework.Tests
{
    public class HashCodeTests
    {
        private const int Seed = 23;
        private const int Combinator = 37;

        [Test]
        public async Task NoValue() => await Assert.That(default(HashCode).ToHashCode()).IsEqualTo(0);

        [Test]
        public async Task SingleValue()
        {
            var input = 123456;
            var expected = (Seed * Combinator) + input.GetHashCode();

            var hashCode = default(HashCode);
            hashCode.Add(input);

            await Assert.That(hashCode.ToHashCode()).IsEqualTo(expected);
        }

        [Test]
        public async Task DoubleValue()
        {
            var input1 = 123456;
            var input2 = 123456.1234;

            var hashCode = default(HashCode);
            hashCode.Add(input1);
            hashCode.Add(input2);
            var result = hashCode.ToHashCode();

            await Assert.That(result).IsNotEqualTo(0);

            await Assert.That(HashCode.Combine(input1, input2)).IsEqualTo(result);
        }

        [Test]
        public async Task TripleValue()
        {
            var input1 = 123456;
            var input2 = 123456.1234;
            var input3 = true;

            var hashCode = default(HashCode);
            hashCode.Add(input1);
            hashCode.Add(input2);
            hashCode.Add(input3);
            var result = hashCode.ToHashCode();

            await Assert.That(result).IsNotEqualTo(0);

            await Assert.That(HashCode.Combine(input1, input2, input3)).IsEqualTo(result);
        }

        [Test]
        public async Task Comparer()
        {
            var comparer = System.StringComparer.Ordinal;
            var input = "DocumentFormat.OpenXml";

            var expected = (Seed * Combinator) + comparer.GetHashCode(input);

            var hashCode = default(HashCode);
            hashCode.Add(input, comparer);
            var result = hashCode.ToHashCode();

            await Assert.That(result).IsEqualTo(expected);
        }
    }
}

#endif
