// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

internal struct FeatureContainer
{
    readonly int _initialCapacity = 2;
    Dictionary<Type, object>? _features;
    volatile int _containerRevision;

    public FeatureContainer(int initialCapacity = 2)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(initialCapacity);

        _initialCapacity = initialCapacity;
        _features = null;
        _containerRevision = 0;
    }

    public int Revision => _containerRevision;

    public IEnumerable<Type> Types => _features?.Keys ?? Enumerable.Empty<Type>();

    public object? this[Type key]
    {
        get
        {
            if (_features is null)
            {
                return null;
            }

            return _features.TryGetValue(key, out var value) ? value : null;
        }

        set
        {
            if (value is null)
            {
                if (_features is not null && _features.Remove(key))
                {
                    _containerRevision++;
                }

                return;
            }

            _features ??= new(_initialCapacity);

            _features[key] = value;
            _containerRevision++;
        }
    }

    public TFeature? Get<TFeature>() => (TFeature?)this[typeof(TFeature)];

    public void Set<TFeature>(TFeature? instance) => this[typeof(TFeature)] = instance;
}
