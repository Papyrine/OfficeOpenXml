// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using static OfficeOpenXml.Tests.TestAssets;

namespace OfficeOpenXml.Tests.CommentExPeople;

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
        using var stream = GetStream(Generated.CommentExPeople, true);

        var testEntities = new TestEntities();
        await testEntities.ReadElements(stream);
    }

    /// <summary>
    /// Element editing test for "Comment PeoplePart".
    /// </summary>
    [Test]
    public async Task CommentExPeople02EditElement()
    {
        using var stream = GetStream(Generated.CommentExPeople, true);

        var testEntities = new TestEntities();
        testEntities.EditElements(stream);
        await testEntities.VerifyElements(stream);
    }
}
