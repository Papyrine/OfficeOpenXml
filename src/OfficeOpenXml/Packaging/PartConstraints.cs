// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;

sealed class PartConstraints : IEnumerable<string>
{
    readonly Dictionary<string, PartConstraintRule> rules = [];

    public void Add(string relationship, string? contentType, bool minOccursIsNonZero, bool maxOccursGreatThanOne, FileFormatVersions versions)
    {
        var info = new PartConstraintRule(relationship, contentType, minOccursIsNonZero, maxOccursGreatThanOne, versions);
        rules.Add(info.RelationshipType, info);
    }

    public IEnumerable<PartConstraintRule> Rules => rules.Values;

    public bool TryGetRule(string relationshipId, out PartConstraintRule rule)
        => rules.TryGetValue(relationshipId, out rule);

    public IEnumerator<string> GetEnumerator() => rules.Keys.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
