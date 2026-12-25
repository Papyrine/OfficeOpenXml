// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class Paragraphs(bool includeTagOnFirstItem = true) : IEnumerable<object>
{
    readonly List<object> paragraphs = [];

    public bool WriteParaTagOnFirstItem { get; } = includeTagOnFirstItem;

    public void Add(string? paragraph)
    {
        if (!string.IsNullOrEmpty(paragraph))
        {
            paragraphs.Add(paragraph!);
        }
    }

    public void Add(List<string> list)
    {
        if (list.Count > 0)
        {
            paragraphs.Add(list);
        }
    }

    public int Count => paragraphs.Count;

    public IEnumerator<object> GetEnumerator() => paragraphs.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => paragraphs.GetEnumerator();

    public static implicit operator Paragraphs(string? summary) => [summary];
}
