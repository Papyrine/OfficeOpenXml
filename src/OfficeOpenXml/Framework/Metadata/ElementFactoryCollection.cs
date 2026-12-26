// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;

/// <summary>
/// A lookup that identifies properties on an <see cref="OpenXmlElement"/> and caches the schema information
/// from those elements.
/// </summary>
class ElementFactoryCollection
{
    public static readonly ElementFactoryCollection Empty = new([]);

    readonly ElementFactory[] data;

    public ElementFactoryCollection(IEnumerable<ElementFactory> lookup)
    {
        var array = lookup.ToArray();

        Array.Sort(array, ElementChildNameComparer.Instance);

        data = array;
    }

    public int Count => data.Length;

    public IEnumerable<ElementFactory> Elements => data;

    // This is on a hot-path and using a dictionary adds substantial time to the lookup. Most child lists are small, so they
    // are stored sorted, and searched without creating an ElementFactory to compare with: that was one for every element
    // that is read.
    public OpenXmlElement? Create(in OpenXmlQualifiedName qname)
    {
        if (data.Length <= 4)
        {
            for (var i = 0; i < data.Length; i++)
            {
                if (data[i].Type.Name.Equals(qname))
                {
                    return data[i].Create();
                }
            }

            return null;
        }

        var low = 0;
        var high = data.Length - 1;

        while (low <= high)
        {
            var middle = low + ((high - low) >> 1);
            var comparison = data[middle].Type.Name.CompareTo(qname);

            if (comparison == 0)
            {
                return data[middle].Create();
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
