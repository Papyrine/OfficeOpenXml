// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Features;

internal sealed class ParagraphIdCollectionFeature : IParagraphIdCollectionFeature
{
    internal static readonly StringComparer Comparer = StringComparer.OrdinalIgnoreCase;

    readonly HashSet<string> _set;

    public ParagraphIdCollectionFeature(IEnumerable<string> set) => _set = new HashSet<string>(set, Comparer);

    public int Count => _set.Count;

    public bool Contains(string id) => _set.Contains(id);

    public IEnumerator<string> GetEnumerator() => _set.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
