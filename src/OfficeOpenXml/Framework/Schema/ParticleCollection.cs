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
    /// Removes the elements that can't be there beside a new one. That is the one of the same type when it occurs once,
    /// and the other items of a choice when that occurs once.
    /// </summary>
    /// <param name="removeSameType">
    /// Whether to remove the elements of the same type even when they can occur many times.
    /// </param>
    public void Clear(bool removeSameType)
    {
        if (elementPath is null || !(removeSameType || elementPath.ReplacesAny))
        {
            return;
        }

        var enumerator = new OpenXmlCompositeElementEnumerator(this);

        // We track an item to remove and do it after the enumerator is advanced to we don't try to remove
        // the current element which would break the enumeration.
        var remove = default(OpenXmlElement);

        while (enumerator.MoveNext())
        {
            remove?.Remove();
            remove = null;

            // Each type has one path, so the same path is the same type
            if (enumerator.Path is { } current && ((removeSameType && current == elementPath) || elementPath.Replaces(current)))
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

        // Usually, many elements of one type are added after each other. This doesn't read all of them for each.
        if (element.LastChild is { } last && last.Metadata == value.Metadata)
        {
            element.InsertAfter(value, last);
            return true;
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

    /// <summary>
    /// Gets the child that a new element goes after, or null when it goes first. It goes right before the first child
    /// that belongs after it, and last when there is none. The children that the schema has no position for, such as
    /// comments, don't count, so it goes first when all the others belong after it.
    /// </summary>
    OpenXmlElement? GetNode()
    {
        if (elementPath is null)
        {
            return null;
        }

        var enumerator = new OpenXmlCompositeElementEnumerator(this, readAlternateContent: true);
        var isFirst = true;

        while (enumerator.MoveNext())
        {
            if (elementPath.CompareTo(enumerator.Path) < 0)
            {
                return enumerator.Current!.PreviousSibling();
            }

            isFirst = false;
        }

        // The last child can be one without a position, which the enumerator doesn't return
        return isFirst ? null : element.LastChild;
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

    /// <param name="collection">The collection with the element to read the children of.</param>
    /// <param name="readAlternateContent">
    /// Whether an mc:AlternateContent is at the position of the elements in it. Otherwise it has none.
    /// </param>
    struct OpenXmlCompositeElementEnumerator(in ParticleCollection collection, bool readAlternateContent = false)
    {
        ParticleCollection collection = collection;
        readonly bool readAlternateContent = readAlternateContent;

        // Children beside each other often have the same type, such as the runs of a paragraph, and then the same path
        ElementMetadata? lastMetadata;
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

            return true;
        }

        /// <summary>
        /// Finds the first child that doesn't belong after the element. When no child has a position, it is the first
        /// one, without a path.
        /// </summary>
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

                if (Path is null && readAlternateContent && Current is AlternateContent)
                {
                    Path = FindContentPath(Current);
                }
            }
            while (Path is null);
        }

        readonly ParticlePath? FindContentPath(OpenXmlElement alternateContent)
        {
            // The mc:Choice elements and the mc:Fallback
            foreach (var branch in alternateContent.ChildElements)
            {
                foreach (var content in branch.ChildElements)
                {
                    if (collection.compiled.Find(content) is { } path)
                    {
                        return path;
                    }
                }
            }

            return null;
        }
    }
}
