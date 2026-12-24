// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable


namespace DocumentFormat.OpenXml.Framework.Tests
{
    public class ReadOnlyArrayTests
    {
        [Test]
        public async Task DefaultDoesntThrow()
        {
            var array = default(ReadOnlyArray<object>);

            await Assert.That(array.IsNull).IsTrue();
            await Assert.That(array.Length).IsEqualTo(0);
            await Assert.That(array.Any()).IsFalse();

            await Assert.That(array.GetEnumerator().MoveNext()).IsFalse();
        }
    }
}
