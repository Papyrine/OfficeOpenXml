// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// These extensions are set up so that it is easier to test a <see cref="CompiledParticle"/> against an <see cref="OpenXmlCompositeElement"/>.
/// </summary>
static class ParticleExtensions
{
    public static ParticleCollection GetCollection(this CompiledParticle compiled, OpenXmlSchemaType type, OpenXmlCompositeElement element)
        => new(type, compiled, element);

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
        IElementMetadata? other = null;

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

    public static bool Set(this CompiledParticle? compiled, OpenXmlCompositeElement parent, OpenXmlElement value)
        => Set(compiled, parent, value, value.Metadata.Type);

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

        collection.Clear();

        if (value is not null)
        {
            return collection.Add(value);
        }

        return true;
    }

    public static CompiledParticle Compile(this CompositeParticle.Builder builder)
        => Compile(builder.Build());

    public static CompiledParticle Compile(this ParticleConstraint? particle)
        => new(particle);
}
