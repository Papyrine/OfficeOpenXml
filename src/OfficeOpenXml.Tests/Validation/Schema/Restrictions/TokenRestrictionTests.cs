// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.


namespace DocumentFormat.OpenXml.Validation.Schema.Restrictions.Tests
{
    public class TokenRestrictionTests
    {
        [Arguments(null, true)]
        [Arguments("", true)]
        [Arguments(" ", false)]
        [Arguments("a ", false)]
        [Arguments("a\nd", false)]
        [Arguments("a\td", false)]
        [Arguments("a\rd", false)]
        [Arguments("abc def", true)]
        [Arguments("abc  def", false)]
        [Test]
        public async Task VerifyTOKEN(string text, bool expected) => await Assert.That(TokenRestriction.VerifyTOKEN(text)).IsEqualTo(expected);
    }
}
