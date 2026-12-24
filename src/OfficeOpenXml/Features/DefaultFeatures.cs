// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Features;

partial class DefaultFeatures : IFeatureCollection
{
    IOpenXmlNamespaceResolver? openXmlNamespaceResolver;
    IElementMetadataFactoryFeature? elementMetadata;

    public object? this[Type key]
    {
        get
        {
            if (key == typeof(IOpenXmlNamespaceResolver))
            {
                if (openXmlNamespaceResolver is null)
                {
                    Interlocked.CompareExchange(ref openXmlNamespaceResolver, new OpenXmlNamespaceResolver(), null);
                }

                return openXmlNamespaceResolver;
            }

            if (key == typeof(IElementMetadataFactoryFeature))
            {
                if (elementMetadata is null)
                {
                    Interlocked.CompareExchange(ref elementMetadata, new ElementMetadataFactoryFeature(), null);
                }

                return elementMetadata;
            }

            return null;
        }
        set => throw new NotSupportedException();
    }

    public static IFeatureCollection Shared { get; } = new DefaultFeatures();

    public bool IsReadOnly => true;

    public int Revision => 0;

    public IEnumerator<KeyValuePair<Type, object>> GetEnumerator()
    {
        yield return GetPair<IOpenXmlNamespaceResolver>();
        yield return GetPair<IElementMetadataFactoryFeature>();
    }

    KeyValuePair<Type, object> GetPair<T>() => new(typeof(T), this[typeof(T)]!);

    public void Set<TFeature>(TFeature? instance) => throw new NotSupportedException();

    public TFeature? Get<TFeature>() => (TFeature?)this[typeof(TFeature)];

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
