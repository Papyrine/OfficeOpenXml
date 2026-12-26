// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml;

/// <summary>
/// A struct that helps enumerate the child elements of an <see cref="OpenXmlElement"/>
/// </summary>
public readonly record struct OpenXmlElementList :
    IReadOnlyList<OpenXmlElement>,
    IEnumerable<OpenXmlElement>
{
    readonly OpenXmlElement container;

    /// <summary>
    /// Creates an instance of <see cref="OpenXmlElementList"/>.
    /// </summary>
    /// <param name="container"></param>
    public OpenXmlElementList(OpenXmlElement container) => this.container = container;

    /// <summary>
    /// Gets a node at the specified index.
    /// </summary>
    /// <param name="index">Index to retrieve the element.</param>
    /// <returns>The element if found.</returns>
    public OpenXmlElement this[int index]
    {
        get
        {
            if (container is OpenXmlCompositeElement composite)
            {
                return composite.GetChildAt(index);
            }

            foreach (var item in this)
            {
                if (index == 0)
                {
                    return item;
                }

                index--;
            }

            throw new ArgumentOutOfRangeException(nameof(index));
        }
    }

    /// <summary>
    /// Gets the number of children the element has.
    /// </summary>
    public int Count
    {
        get
        {
            if (container is OpenXmlCompositeElement composite)
            {
                return composite.CountChildren();
            }

            var num = 0;
            if (container.HasChildren)
            {
                for (var element = container.FirstChild; element is not null; element = element.NextSibling())
                {
                    num++;
                }
            }

            return num;
        }
    }

    /// <summary>
    /// Gets an <see cref="Enumerator"/> for the collection.
    /// </summary>
    /// <returns>The enumerator.</returns>
    public Enumerator GetEnumerator() => new(container);

    /// <summary>
    /// Gets the first item of type <typeparamref name="T"/> in the children.
    /// </summary>
    /// <typeparam name="T">Type to search for.</typeparam>
    /// <returns>First instance if found.</returns>
    public T? First<T>()
        where T : OpenXmlElement
    {
        foreach (var item in this)
        {
            if (item is T t)
            {
                return t;
            }
        }

        return default;
    }

    /// <inheritdoc/>
    public bool Equals(OpenXmlElementList other)
    {
        if (ReferenceEquals(other.container, container))
        {
            return true;
        }

        // Lists are equal if both elements have no children
        return !other.container.HasChildren && !container.HasChildren;
    }

    /// <inheritdoc/>
    public override int GetHashCode() => container.HasChildren ? container.GetHashCode() : Array.Empty<OpenXmlElement>().GetHashCode();

    IEnumerator<OpenXmlElement> IEnumerable<OpenXmlElement>.GetEnumerator() => GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>
    /// An enumerator used for <see cref="OpenXmlElementList"/>.
    /// </summary>
    public struct Enumerator : IEnumerator<OpenXmlElement>
    {
        OpenXmlElement? element;
        OpenXmlElement? current;

        internal Enumerator(OpenXmlElement element)
        {
            this.element = element;
            current = null;
        }

        /// <summary>
        /// Gets the current <see cref="OpenXmlElement"/> for the enumerator.
        /// </summary>
        public OpenXmlElement Current => current!;

        object IEnumerator.Current => Current;

        /// <summary>
        /// Moves the enumerator forward.
        /// </summary>
        /// <returns><c>true</c> if it was moved, <c>false</c> otherwise.</returns>
        public bool MoveNext()
        {
            if (current is not null)
            {
                current = current.NextSibling();
            }
            else if (element is not null)
            {
                current = element.FirstChild;
                element = null;
            }

            return current is not null;
        }

        void IDisposable.Dispose()
        {
        }

        void IEnumerator.Reset() => throw new NotImplementedException();
    }
}
