// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// A lookup that identifies properties on an <see cref="OpenXmlElement"/> and caches the schema information
/// from those elements.
/// </summary>
class ElementFactoryCollection
{
    public static readonly ElementFactoryCollection Empty = new([]);

    const int fewChildren = 4;

    readonly ElementFactory[] data;

    // The same ones, but sorted by local name first. The children of an element are mostly in one namespace, so comparing
    // that first compares the whole of a long text at every step of a search, and finds no difference.
    readonly ElementFactory[] byLocalName;

    public ElementFactoryCollection(IEnumerable<ElementFactory> lookup)
    {
        var array = lookup.ToArray();

        Array.Sort(array, ElementChildNameComparer.Instance);

        data = array;

        if (array.Length <= fewChildren)
        {
            byLocalName = array;
            return;
        }

        byLocalName = [.. array];
        Array.Sort(byLocalName, static (x, y) => CompareLocalNameFirst(x.Type.Name, y.Type.Name));
    }

    static int CompareLocalNameFirst(in OpenXmlQualifiedName x, in OpenXmlQualifiedName y)
    {
        var comparison = string.CompareOrdinal(x.Name, y.Name);

        return comparison == 0
            ? x.Namespace.CompareTo(y.Namespace)
            : comparison;
    }

    public int Count => data.Length;

    public IEnumerable<ElementFactory> Elements => data;

    // This is on a hot-path and using a dictionary adds substantial time to the lookup. Most child lists are small, so they
    // are stored sorted, and searched without creating an ElementFactory to compare with: that was one for every element
    // that is read.
    public OpenXmlElement? Create(in OpenXmlQualifiedName qname)
    {
        var sorted = byLocalName;

        if (sorted.Length <= fewChildren)
        {
            foreach (var item in sorted)
            {
                if (item.Type.Name.Equals(qname))
                {
                    return item.Create();
                }
            }

            return null;
        }

        var low = 0;
        var high = sorted.Length - 1;

        while (low <= high)
        {
            var middle = low + ((high - low) >> 1);
            var comparison = CompareLocalNameFirst(sorted[middle].Type.Name, qname);

            if (comparison == 0)
            {
                return sorted[middle].Create();
            }

            if (comparison < 0)
            {
                low = middle + 1;
            }
            else
            {
                high = middle - 1;
            }
        }

        return null;
    }

    class ElementChildNameComparer : IComparer<ElementFactory>
    {
        public static IComparer<ElementFactory> Instance { get; } = new ElementChildNameComparer();

        ElementChildNameComparer()
        {
        }

        public int Compare(ElementFactory? x, ElementFactory? y)
        {
            if (x is null && y is null)
            {
                return 0;
            }

            if (x is null)
            {
                return -1;
            }

            if (y is null)
            {
                return 1;
            }

            return x.Type.Name.CompareTo(y.Type.Name);
        }
    }
}
