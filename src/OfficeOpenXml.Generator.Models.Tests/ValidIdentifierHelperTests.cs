// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Generator;

namespace DocumentFormat.OpenXml.Generator.Models.Tests;

public class ValidIdentifierHelperTests
{
    [Test]
    public async Task NullReturnsFalse() => await Assert.That(ValidIdentifierHelper.IsValidIdentifier(null!)).IsFalse();

    [Test]
    public async Task EmptyStringReturnsFalse() => await Assert.That(ValidIdentifierHelper.IsValidIdentifier(string.Empty)).IsFalse();

    [Test]
    public async Task LongerThan512ReturnsFalse() => await Assert.That(ValidIdentifierHelper.IsValidIdentifier(new string('a', 513))).IsFalse();

    [Test]
    public async Task Exactly512ReturnsTrue() => await Assert.That(ValidIdentifierHelper.IsValidIdentifier(new string('a', 512))).IsTrue();

    [Test]
    public async Task KeywordReturnsFalse() => await Assert.That(ValidIdentifierHelper.IsValidIdentifier("class")).IsFalse();

    [Test]
    public async Task NonKeywordReturnsTrue() => await Assert.That(ValidIdentifierHelper.IsValidIdentifier("myVariable")).IsTrue();

    [Test]
    public async Task AtPrefixedKeywordReturnsTrue() => await Assert.That(ValidIdentifierHelper.IsValidIdentifier("@class")).IsTrue();

    [Test]
    public async Task AtPrefixedNonKeywordReturnsTrue() => await Assert.That(ValidIdentifierHelper.IsValidIdentifier("@myVariable")).IsTrue();

    [Test]
    public async Task AtAloneReturnsFalse() =>
        // "@" alone is not a valid identifier — after stripping '@', the remaining value is empty
        await Assert.That(ValidIdentifierHelper.IsValidIdentifier("@")).IsFalse();
}
