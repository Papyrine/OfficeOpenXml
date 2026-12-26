// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

struct FeatureContainer
{
    readonly int initialCapacity = 2;
    Dictionary<Type, object>? features;
    volatile int containerRevision;

    public FeatureContainer(int initialCapacity = 2)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(initialCapacity);

        this.initialCapacity = initialCapacity;
        features = null;
        containerRevision = 0;
    }

    public readonly int Revision => containerRevision;

    public readonly IEnumerable<Type> Types => features?.Keys ?? Enumerable.Empty<Type>();

    public object? this[Type key]
    {
        readonly get
        {
            if (features is null)
            {
                return null;
            }

            // This runs for nearly every element, and GetValueOrDefault is slower because it goes through an interface
            // ReSharper disable once CanSimplifyDictionaryTryGetValueWithGetValueOrDefault
            return features.TryGetValue(key, out var value) ? value : null;
        }

        set
        {
            if (value is null)
            {
                if (features is not null && features.Remove(key))
                {
                    containerRevision++;
                }

                return;
            }

            features ??= [with(initialCapacity)];

            features[key] = value;
            containerRevision++;
        }
    }

    public readonly TFeature? Get<TFeature>() => (TFeature?)this[typeof(TFeature)];

    public void Set<TFeature>(TFeature? instance) => this[typeof(TFeature)] = instance;
}
