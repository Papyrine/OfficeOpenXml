// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;

readonly struct AttributeCollection : IEnumerable<AttributeCollection.AttributeEntry>
{
    readonly OpenXmlSimpleType?[] data;
    readonly ReadOnlyArray<AttributeMetadata> attributes;

    public AttributeCollection(ReadOnlyArray<AttributeMetadata> tags)
    {
        attributes = tags;

        if (tags.Length == 0)
        {
            data = [];
        }
        else
        {
            data = new OpenXmlSimpleType[tags.Length];
        }
    }

    public bool IsEmpty => data is null;

    public bool Any() => Length > 0;

    public AttributeEntry GetProperty(string propertyName) => this[GetIndex(propertyName)];

    public AttributeEntry this[int index] => new(this, index);

    public AttributeEntry this[in OpenXmlQualifiedName qname] => this[GetIndex(qname)];

    public int Length => attributes.Length;

    int GetIndex(in OpenXmlQualifiedName qname)
    {
        for (var i = 0; i < attributes.Length; i++)
        {
            var tag = attributes[i];

            if (qname.Equals(tag.QName))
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

    public struct Enumerator : IEnumerator<AttributeEntry>
    {
        readonly AttributeCollection collection;
        int index;

        public Enumerator(in AttributeCollection collection)
        {
            this.collection = collection;
            index = -1;
        }

        public AttributeEntry Current => collection[index];

        object IEnumerator.Current => Current;

        public bool MoveNext() => ++index < collection.Length;

        void IDisposable.Dispose()
        {
        }

        void IEnumerator.Reset() => throw new NotImplementedException();
    }

    public readonly struct AttributeEntry
    {
        readonly AttributeCollection collection;

        readonly int index;

        public AttributeEntry(in AttributeCollection collection, int index)
        {
            this.collection = collection;
            this.index = index;
        }

        public bool IsNil => index == -1 || collection.attributes.IsNull || collection.data is null;

        public ref readonly AttributeMetadata Property => ref collection.attributes[index];

        public ref OpenXmlSimpleType? Value => ref collection.data[index];
    }
}
