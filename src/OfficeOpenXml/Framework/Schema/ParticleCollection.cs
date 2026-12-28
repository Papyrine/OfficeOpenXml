// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// This struct represents a way to access elements in a structured way based on its compiled particle.
/// </summary>
readonly struct ParticleCollection : IEnumerable<OpenXmlElement>
{
    readonly OpenXmlSchemaType type;
    readonly OpenXmlCompositeElement element;
    readonly CompiledParticle compiled;
    readonly ParticlePath? elementPath;

    internal ParticleCollection(in OpenXmlSchemaType type, CompiledParticle compiled, OpenXmlCompositeElement element)
    {
        this.type = type;
        this.element = element;
        this.compiled = compiled;
        elementPath = compiled.Find(type);
    }

    /// <summary>
    /// Clears any elements that compare as equal based on the schema particles. For example, equivalent choice
    /// items will be removed.
    /// </summary>
    public void Clear()
    {
        var enumerator = new OpenXmlCompositeElementEnumerator(this);

        // We track an item to remove and do it after the enumerator is advanced to we don't try to remove
        // the current element which would break the enumeration.
        var remove = default(OpenXmlElement);

        while (enumerator.MoveNext())
        {
            remove?.Remove();
            remove = null;

            if (enumerator.Path is { } current && elementPath is not null && current.Equals(elementPath))
            {
                remove = enumerator.Current;
            }
        }

        remove?.Remove();
    }

    /// <summary>
    /// Gets a value indicating whether the collection has value or not.
    /// </summary>
    public bool IsNil => elementPath is null;

    /// <summary>
    /// Adds an element into the collection at the appropriate location.
    /// </summary>
    /// <param name="value">Element to add.</param>
    /// <returns><c>true</c> if the element was added, and <c>false</c> if not.</returns>
    public bool Add(OpenXmlElement value)
    {
        if (IsNil)
        {
            return false;
        }

        var node = GetNode();

        if (node is null)
        {
            element.PrependChild(value);
        }
        else
        {
            element.InsertAfter(value, node);
        }

        return true;
    }

    /// <summary>
    /// Gets whether the <paramref name="item"/> exists in the collection.
    /// </summary>
    /// <param name="item">The item to search for.</param>
    /// <returns><c>true</c> if the element was found, and <c>false</c> if not.</returns>
    public bool Contains(OpenXmlElement item)
    {
        foreach (var child in this)
        {
            if (Equals(child, item))
            {
                return true;
            }
        }

        return false;
    }

    OpenXmlElement? GetNode()
    {
        if (elementPath is null)
        {
            return null;
        }

        var enumerator = new OpenXmlCompositeElementEnumerator(this);

        while (enumerator.MoveNext())
        {
            var data = enumerator.Current!;
            var compared = elementPath.CompareTo(enumerator.Path);

            if (compared < 0)
            {
                return data.PreviousSibling();
            }

            if (compared == 0)
            {
                var result = enumerator.Current;

                while (enumerator.MoveNext() && elementPath.Equals(enumerator.Path))
                {
                    result = enumerator.Current;
                }

                return result;
            }

            if (data == element.LastChild)
            {
                return data;
            }
        }

        return null;
    }

    public Enumerator GetEnumerator() => new(element, type);

    IEnumerator<OpenXmlElement> IEnumerable<OpenXmlElement>.GetEnumerator() => GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    public struct Enumerator : IEnumerator<OpenXmlElement>
    {
        readonly OpenXmlSchemaType type;
        OpenXmlElement? child;

        internal Enumerator(OpenXmlElement element, in OpenXmlSchemaType type)
        {
            this.type = type;
            child = element.FirstChild;
            Current = null!;
        }

        public OpenXmlElement Current { get; private set; }

        readonly object IEnumerator.Current => Current;

        readonly void IDisposable.Dispose()
        {
        }

        public bool MoveNext()
        {
            Current = null!;

            while (child is not null)
            {
                if (child.Metadata.Type == type)
                {
                    Current = child;
                    child = child.NextSibling();
                    return true;
                }

                child = child.NextSibling();
            }

            return false;
        }

        void IEnumerator.Reset() => throw new NotImplementedException();
    }

    struct OpenXmlCompositeElementEnumerator(in ParticleCollection collection)
    {
        ParticleCollection collection = collection;

        // Children beside each other often have the same type, such as the runs of a paragraph, and then the same path
        IElementMetadata? lastMetadata;
        ParticlePath? lastPath;

        public OpenXmlElement? Current { get; private set; }

        public ParticlePath? Path { get; private set; }

        bool Complete()
        {
            collection = default;
            Path = null;
            Current = null;
            return false;
        }

        [MemberNotNullWhen(false, nameof(Current))]
        readonly bool IsComplete => Current is null || Current == collection.element.FirstChild;

        public bool MoveNext()
        {
            if (collection.IsNil)
            {
                return false;
            }

            if (Current is null)
            {
                return Initialize();
            }

            Advance();

            if (IsComplete)
            {
                return Complete();
            }

            if (collection.elementPath is { Type: ParticleType.All } elementPath && !elementPath.IsSibling(Path))
            {
                return Complete();
            }

            return true;
        }

        bool Initialize()
        {
            Advance();

            if (Current is null || collection.elementPath is null)
            {
                return Complete();
            }

            while (collection.elementPath.CompareTo(Path) < 0)
            {
                if (Current == collection.element.LastChild)
                {
                    return false;
                }

                Advance();

                if (IsComplete)
                {
                    return Complete();
                }
            }

            return true;
        }

        void Advance()
        {
            do
            {
                if (Current is null)
                {
                    Current = collection.element.FirstChild;

                    if (Current is null)
                    {
                        return;
                    }
                }
                else
                {
                    Current = Current.Next;

                    if (IsComplete)
                    {
                        return;
                    }
                }

                var metadata = Current.Metadata;

                if (metadata != lastMetadata)
                {
                    lastPath = collection.compiled.Find(metadata.Type);
                    lastMetadata = metadata;
                }

                Path = lastPath;
            }
            while (Path is null);
        }
    }
}
