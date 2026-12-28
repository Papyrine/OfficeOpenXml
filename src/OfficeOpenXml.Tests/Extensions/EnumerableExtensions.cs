// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

// ReSharper disable ReturnTypeCanBeNotNullable
public static class EnumerableExtensions
{
    /// <summary>Pick the second element from source collection.  If only one, then return the first.</summary>
    /// <typeparam name="TSource">Type of collection content</typeparam>
    /// <param name="source">source collection</param>
    /// <returns>chosen element of source collection</returns>
    public static TSource? PickSecond<TSource>(this IEnumerable<TSource> source) =>
        source.Take(2).LastOrDefault();

    /// <summary> Pick an element from source collection randomly. </summary>
    /// <typeparam name="TSource">Type of collection content</typeparam>
    /// <param name="source">source collection</param>
    /// <param name="predicate">predicate on collection element</param>
    /// <returns>chosen element of source collection</returns>
    public static TSource? PickFirst<TSource>(this IEnumerable<TSource> source, Func<TSource, bool> predicate) =>
        source.FirstOrDefault(predicate);
}
