// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

readonly struct AttributeCollection(ReadOnlyArray<AttributeMetadata> tags, object?[] data) : IEnumerable<AttributeCollection.AttributeEntry>
{
    // Each has the text that the attribute was loaded with, or an OpenXmlSimpleType for it. That is only created when
    // something asks for the value, because most attributes are only read and written as text.
    readonly object?[] data = data;
    readonly ReadOnlyArray<AttributeMetadata> attributes = tags;

    /// <summary>
    /// Makes room for the values of the given attributes. An <see cref="AttributeCollection"/> shows them.
    /// </summary>
    public static object?[] CreateData(ReadOnlyArray<AttributeMetadata> tags)
        => tags.Length == 0 ? [] : new object[tags.Length];

    public bool Any() => Length > 0;

    public AttributeEntry GetProperty(string propertyName) => this[GetIndex(propertyName)];

    public AttributeEntry this[int index] => new(this, index);

    public AttributeEntry this[in OpenXmlQualifiedName qname] => this[GetIndex(qname)];

    public int Length => attributes.Length;

    int GetIndex(in OpenXmlQualifiedName qname) => IndexOf(attributes, qname);

    public static int IndexOf(ReadOnlyArray<AttributeMetadata> attributes, in OpenXmlQualifiedName qname)
    {
        for (var i = 0; i < attributes.Length; i++)
        {
            if (qname.Equals(attributes[i].QName))
            {
                return i;
            }
        }

        return -1;
    }

    int GetIndex(string propertyName)
    {
        for (var i = 0; i < attributes.Length; i++)
        {
            var property = attributes[i];

            if (property.PropertyName.Equals(propertyName, StringComparison.Ordinal))
            {
                return i;
            }
        }

        return -1;
    }

    public Enumerator GetEnumerator() => new(in this);

    IEnumerator<AttributeEntry> IEnumerable<AttributeEntry>.GetEnumerator() => GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    public struct Enumerator(in AttributeCollection collection) : IEnumerator<AttributeEntry>
    {
        readonly AttributeCollection collection = collection;
        int index = -1;

        public readonly AttributeEntry Current => collection[index];

        readonly object IEnumerator.Current => Current;

        public bool MoveNext() => ++index < collection.Length;

        readonly void IDisposable.Dispose()
        {
        }

        void IEnumerator.Reset() => throw new NotImplementedException();
    }

    public readonly struct AttributeEntry(in AttributeCollection collection, int index)
    {
        readonly AttributeCollection collection = collection;

        public bool IsNil => index == -1 || collection.attributes.IsNull;

        public ref readonly AttributeMetadata Property => ref collection.attributes[index];

        /// <summary>
        /// Gets whether the attribute is set, without creating its value.
        /// </summary>
        public bool HasValue => !IsNil && collection.data[index] is not null;

        /// <summary>
        /// Gets or sets the value. An attribute that was loaded only has its text until this is first read. The value
        /// that is created then is kept, because callers change it in place.
        /// </summary>
        public OpenXmlSimpleType? Value
        {
            get
            {
                while (true)
                {
                    var current = collection.data[index];

                    if (current is not string text)
                    {
                        return (OpenXmlSimpleType?) current;
                    }

                    var created = CreateNew();
                    created.InnerText = text;

                    // The text is what was loaded, or it was set in a way that marked the element as changed. So a
                    // part isn't saved because one of its values was read.
                    created.MarkAsLoaded();

                    // Another thread may have created it meanwhile, and everything has to get the same one
                    if (ReferenceEquals(Interlocked.CompareExchange(ref collection.data[index], created, current), current))
                    {
                        return created;
                    }
                }
            }

            set
            {
                if (value is not null &&
                    Property.AllowsUnit)
                {
                    value.AllowsUnit = true;
                }

                collection.data[index] = value;
            }
        }

        /// <summary>
        /// Gets or sets the text of the attribute, without creating its value. Setting it changes the value when there
        /// already is one.
        /// </summary>
        public string? InnerText
        {
            get => collection.data[index] switch
            {
                string text => text,
                OpenXmlSimpleType value => value.InnerText,
                _ => null,
            };

            set
            {
                if (collection.data[index] is OpenXmlSimpleType existing)
                {
                    existing.InnerText = value;
                }
                else if (value is not null)
                {
                    collection.data[index] = value;
                }
                else
                {
                    // An attribute without text still needs a value, to be written
                    collection.data[index] = CreateNew();
                }
            }
        }

        /// <summary>
        /// Gets the text or the value, whichever the attribute has now.
        /// </summary>
        public object? RawValue => collection.data[index];

        OpenXmlSimpleType CreateNew()
        {
            var created = Property.CreateNew();

            if (Property.AllowsUnit)
            {
                created.AllowsUnit = true;
            }

            return created;
        }
    }
}
