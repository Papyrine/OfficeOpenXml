// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// These extensions are set up so that it is easier to test a <see cref="CompiledParticle"/> against an <see cref="OpenXmlCompositeElement"/>.
/// </summary>
static class ParticleExtensions
{
    public static OpenXmlElement? Get(this CompiledParticle? compiled, OpenXmlCompositeElement element, OpenXmlSchemaType type)
    {
        if (compiled is null)
        {
            return null;
        }

        var first = element.FirstChild;

        if (first is null)
        {
            return null;
        }

        var child = first;
        ElementMetadata? other = null;

        do
        {
            var metadata = child.Metadata;

            // Children beside each other often have the same type, such as the runs of a paragraph
            if (metadata != other)
            {
                if (metadata.Type == type)
                {
                    return child;
                }

                other = metadata;
            }

            child = child.Next;
        }
        while (child is not null && child != first);

        return null;
    }

    /// <summary>
    /// Adds an element at its position, and removes what can't be there beside it.
    /// </summary>
    public static bool Add(this CompiledParticle? compiled, OpenXmlCompositeElement parent, OpenXmlElement value)
    {
        if (compiled is null)
        {
            return false;
        }

        var collection = new ParticleCollection(value.Metadata.Type, compiled, parent);

        collection.Clear(removeSameType: false);

        return collection.Add(value);
    }

    public static bool Set(this CompiledParticle? compiled, OpenXmlCompositeElement parent, OpenXmlElement value)
        => Set(compiled, parent, value, value.Metadata.Type);

    /// <summary>
    /// Replaces the elements of a type with an element, or removes them when it is null. This also removes what can't be
    /// there beside it.
    /// </summary>
    public static bool Set(this CompiledParticle? compiled, OpenXmlCompositeElement parent, OpenXmlElement? value, OpenXmlSchemaType? type)
    {
        if (type is null)
        {
            return false;
        }

        if (compiled is null)
        {
            return false;
        }

        var collection = new ParticleCollection(type.Value, compiled, parent);

        collection.Clear(removeSameType: true);

        if (value is not null)
        {
            return collection.Add(value);
        }

        return true;
    }

    public static CompiledParticle Compile(this ParticleConstraint? particle)
        => new(particle);
}
