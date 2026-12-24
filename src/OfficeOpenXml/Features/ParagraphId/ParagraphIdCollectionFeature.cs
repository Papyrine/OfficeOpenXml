// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Features;

sealed class ParagraphIdCollectionFeature : IParagraphIdCollectionFeature
{
    internal static readonly StringComparer Comparer = StringComparer.OrdinalIgnoreCase;

    readonly HashSet<string> set;

    public ParagraphIdCollectionFeature(IEnumerable<string> set) => this.set = new(set, Comparer);

    public int Count => set.Count;

    public bool Contains(string id) => set.Contains(id);

    public IEnumerator<string> GetEnumerator() => set.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
