// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

public class CompiledParticleTests
{
    [Test]
    public async Task InvalidElementTest()
    {
        var t2 = new T2();
        var particle = new ElementParticle(T1.ElementType, 0, 1)
            .Compile();
        var data = new TestOpenXmlCompositeElement();

        await Assert.That(particle.Set(data, t2)).IsFalse();
        await Assert.That(particle.Get(data, T2.ElementType)).IsNull();
    }

    [Test]
    public async Task AllElements()
    {
        var particle = new CompositeParticle.Builder(ParticleType.Sequence, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new ElementParticle(T2.ElementType, 0, 1),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();
        var t1a = new T1();
        var t1b = new T1();
        var t2a = new T2();

        data.AppendChild(t1a);
        data.AppendChild(t2a);
        data.AppendChild(t1b);

        var items = particle.GetCollection(T1.ElementType, data).ToList();
        await Assert.That(items).Count().IsEqualTo(2);
        await Assert.That(items[0]).IsSameReferenceAs(t1a);
        await Assert.That(items[1]).IsSameReferenceAs(t1b);
    }

    [Test]
    public async Task SequenceAdd()
    {
        var particle = new CompositeParticle.Builder(ParticleType.Sequence, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new ElementParticle(T2.ElementType, 0, 1),
            new ElementParticle(T3.ElementType, 0, 1),
            new ElementParticle(T4.ElementType, 0, 1),
            new ElementParticle(T5.ElementType, 0, 1),
            new ElementParticle(T6.ElementType, 0, 1),
        }.Compile();

        var data = new TestOpenXmlCompositeElement();
        var t1 = new T1();
        var t3 = new T3();
        var t5 = new T5();

        await Assert.That(data).IsEmpty();

        particle.GetCollection(T1.ElementType, data).Add(t1);
        var items = data.ToList();
        await Assert.That(items).Count().IsEqualTo(1);
        await Assert.That(t1).IsSameReferenceAs(items[0]);

        particle.GetCollection(T3.ElementType, data).Add(t3);
        var items2 = data.ToList();
        await Assert.That(items2).Count().IsEqualTo(2);
        await Assert.That(t1).IsSameReferenceAs(items2[0]);
        await Assert.That(t3).IsSameReferenceAs(items2[1]);

        particle.GetCollection(T5.ElementType, data).Add(t5);
        var items3 = data.ToList();
        await Assert.That(items3).Count().IsEqualTo(3);
        await Assert.That(t1).IsSameReferenceAs(items3[0]);
        await Assert.That(t3).IsSameReferenceAs(items3[1]);
        await Assert.That(t5).IsSameReferenceAs(items3[2]);
    }

    [Test]
    public async Task ElementTest()
    {
        var particle = new ElementParticle(T1.ElementType, 0, 1)
            .Compile();
        var data = new TestOpenXmlCompositeElement();

        await Assert.That(particle.Set(data, new T1())).IsTrue();
        await Assert.That(particle.Get(data, T1.ElementType)).IsTypeOf<T1>();
    }

    [Test]
    public async Task TwoElementInSequenceTestBackwards()
    {
        var particle = new CompositeParticle.Builder(ParticleType.Sequence, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new ElementParticle(T2.ElementType, 0, 1),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();

        var t1 = new T1();
        var t2 = new T2();

        await Assert.That(particle.Set(data, t2)).IsTrue();
        await Assert.That(particle.Set(data, t1)).IsTrue();

        var items = data.ToList();
        await Assert.That(items).Count().IsEqualTo(2);
        await Assert.That(items[0]).IsSameReferenceAs(t1);
        await Assert.That(items[1]).IsSameReferenceAs(t2);
    }

    [Test]
    public async Task TwoElementInSequenceTest()
    {
        var particle = new CompositeParticle.Builder(ParticleType.Sequence, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new ElementParticle(T2.ElementType, 0, 1),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();

        var t1 = new T1();
        var t2 = new T2();

        await Assert.That(particle.Set(data, t1)).IsTrue();
        await Assert.That(particle.Set(data, t2)).IsTrue();

        var items = data.ToList();
        await Assert.That(items).Count().IsEqualTo(2);
        await Assert.That(items[0]).IsSameReferenceAs(t1);
        await Assert.That(items[1]).IsSameReferenceAs(t2);
    }

    [Test]
    public async Task TwoElementInAll()
    {
        var particle = new CompositeParticle.Builder(ParticleType.All, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new ElementParticle(T2.ElementType, 0, 1),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();

        var t1 = new T1();
        var t2 = new T2();

        await Assert.That(particle.Set(data, t1)).IsTrue();
        await Assert.That(particle.Set(data, t2)).IsTrue();

        var items = data.ToList();
        await Assert.That(items).Count().IsEqualTo(2);
        await Assert.That(items[0]).IsSameReferenceAs(t1);
        await Assert.That(items[1]).IsSameReferenceAs(t2);
    }

    [Test]
    public async Task ElementInAllList()
    {
        var particle = new CompositeParticle.Builder(ParticleType.All, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new ElementParticle(T2.ElementType, 0, 1),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();

        var t1a = new T1();
        var t1b = new T1();
        var t1c = new T1();
        var t2 = new T2();

        data.PrependChild(t1a);
        data.PrependChild(t1b);
        data.PrependChild(t2);
        data.PrependChild(t1c);

        var items = particle.GetCollection(T1.ElementType, data).ToList();
        await Assert.That(items).Count().IsEqualTo(3);
        await Assert.That(items[0]).IsSameReferenceAs(t1c);
        await Assert.That(items[1]).IsSameReferenceAs(t1b);
        await Assert.That(items[2]).IsSameReferenceAs(t1a);
    }

    [Test]
    public async Task CollectionInAll()
    {
        var particle = new CompositeParticle.Builder(ParticleType.All, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new ElementParticle(T2.ElementType, 0, 10),
            new ElementParticle(T3.ElementType, 0, 1),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();

        var t1 = new T1();
        var t2a = new T2();
        var t2b = new T2();
        var t2c = new T2();

        await Assert.That(particle.Set(data, t1)).IsTrue();
        var items = data.ToList();
        await Assert.That(items).Count().IsEqualTo(1);
        await Assert.That(items[0]).IsSameReferenceAs(t1);

        await Assert.That(particle.Set(data, t2a)).IsTrue();
        var items2 = data.ToList();
        await Assert.That(items2).Count().IsEqualTo(2);
        await Assert.That(items2[0]).IsSameReferenceAs(t1);
        await Assert.That(items2[1]).IsSameReferenceAs(t2a);

        await Assert.That(particle.Set(data, t2b)).IsTrue();
        var items3 = data.ToList();
        await Assert.That(items3).Count().IsEqualTo(2);
        await Assert.That(items3[0]).IsSameReferenceAs(t1);
        await Assert.That(items3[1]).IsSameReferenceAs(t2b);

        await Assert.That(particle.GetCollection(T2.ElementType, data).Add(t2c)).IsTrue();
        var items4 = data.ToList();
        await Assert.That(items4).Count().IsEqualTo(3);
        await Assert.That(items4[0]).IsSameReferenceAs(t1);
        await Assert.That(items4[1]).IsSameReferenceAs(t2b);
        await Assert.That(items4[2]).IsSameReferenceAs(t2c);

        await Assert.That(particle.Set(data, t2a)).IsTrue();
        var items5 = data.ToList();
        await Assert.That(items5).Count().IsEqualTo(2);
        await Assert.That(items5[0]).IsSameReferenceAs(t1);
        await Assert.That(items5[1]).IsSameReferenceAs(t2a);
    }

    [Test]
    public async Task TwoElementInAllBackwards()
    {
        var particle = new CompositeParticle.Builder(ParticleType.All, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new ElementParticle(T2.ElementType, 0, 1),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();

        var t1 = new T1();
        var t2 = new T2();

        await Assert.That(particle.Set(data, t2)).IsTrue();
        await Assert.That(particle.Set(data, t1)).IsTrue();

        var items = data.ToList();
        await Assert.That(items).Count().IsEqualTo(2);
        await Assert.That(items[0]).IsSameReferenceAs(t2);
        await Assert.That(items[1]).IsSameReferenceAs(t1);
    }

    [Test]
    public async Task AllInSequence()
    {
        var particle = new CompositeParticle.Builder(ParticleType.Sequence, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new CompositeParticle.Builder(ParticleType.All, 0, 1)
            {
                new ElementParticle(T2.ElementType, 0, 1),
                new ElementParticle(T3.ElementType, 0, 1),
            },
            new ElementParticle(T4.ElementType, 0, 1),
        }.Compile();
        var t1 = new T1();
        var t2 = new T2();
        var t3 = new T3();
        var t4 = new T4();
        var data = new TestOpenXmlCompositeElement();

        data.Append(t1, t4);

        await Assert.That(particle.Set(data, t2)).IsTrue();
        await Assert.That(data.SequenceEqual([t1, t2, t4])).IsTrue();

        await Assert.That(particle.Set(data, t3)).IsTrue();
        await Assert.That(data.SequenceEqual([t1, t2, t3, t4])).IsTrue();

        // Replaces only the one with the same type
        var second = new T2();
        await Assert.That(particle.Set(data, second)).IsTrue();
        await Assert.That(data.SequenceEqual([t1, t3, second, t4])).IsTrue();
    }

    [Test]
    public async Task AddReplacesOnlyWhatOccursOnce()
    {
        // A choice that occurs once, with an element that can repeat and a choice that can
        var particle = new CompositeParticle.Builder(ParticleType.Sequence, 1, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new CompositeParticle.Builder(ParticleType.Choice, 0, 1)
            {
                new ElementParticle(T2.ElementType, 0, 0),
                new CompositeParticle.Builder(ParticleType.Group, 0, 0)
                {
                    new CompositeParticle.Builder(ParticleType.Choice, 1, 1)
                    {
                        new ElementParticle(T3.ElementType, 1, 1),
                        new ElementParticle(T4.ElementType, 1, 1),
                    },
                },
            },
            new ElementParticle(T5.ElementType, 0, 2),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();

        await Add("name1", new T1());
        await Add("name1 name5", new T5());
        await Add("name1 name2 name5", new T2());
        await Add("name1 name2 name2 name5", new T2());

        // Replaces the other item of the outer choice, but not those of the inner one
        await Add("name1 name3 name5", new T3());
        await Add("name1 name3 name4 name5", new T4());
        await Add("name1 name3 name4 name3 name5", new T3());
        await Add("name1 name2 name5", new T2());

        await Add("name1 name2 name5 name5", new T5());
        await Add("name1 name2 name5 name5", new T1());

        // Setting replaces its own type too, as a property does
        await Assert.That(particle.Set(data, new T5())).IsTrue();
        await Assert.That(Names()).IsEqualTo("name1 name2 name5");

        await Assert.That(particle.Add(data, new T6())).IsFalse();
        await Assert.That(Names()).IsEqualTo("name1 name2 name5");

        async Task Add(string expected, OpenXmlElement element)
        {
            await Assert.That(particle.Add(data, element)).IsTrue();
            await Assert.That(Names()).IsEqualTo(expected);
            await Assert.That(data.Contains(element)).IsTrue();
        }

        string Names() => string.Join(" ", data.Select(_ => _.LocalName));
    }

    [Test]
    public async Task TwoElementOneCollectionInSequenceTest()
    {
        var particle = new CompositeParticle.Builder(ParticleType.Sequence, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new ElementParticle(T2.ElementType, 1, 10),
            new ElementParticle(T3.ElementType, 0, 1),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();

        var t1 = new T1();
        var t2a = new T2();
        var t2b = new T2();
        var t3 = new T3();

        await Assert.That(particle.Set(data, t3)).IsTrue();
        await Assert.That(particle.GetCollection(T2.ElementType, data).Add(t2a)).IsTrue();
        await Assert.That(particle.Set(data, t1)).IsTrue();
        await Assert.That(particle.GetCollection(T2.ElementType, data).Add(t2b)).IsTrue();

        var items = data.ToList();
        await Assert.That(items).Count().IsEqualTo(4);
        await Assert.That(items[0]).IsSameReferenceAs(t1);
        await Assert.That(items[1]).IsSameReferenceAs(t2a);
        await Assert.That(items[2]).IsSameReferenceAs(t2b);
        await Assert.That(items[3]).IsSameReferenceAs(t3);
    }

    [Test]
    public async Task InvalidElementInSequenceTest()
    {
        var particle = new CompositeParticle.Builder(ParticleType.Sequence, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();

        await Assert.That(particle.Set(data, new T2())).IsFalse();
        await Assert.That(particle.Get(data, T2.ElementType)).IsNull();
    }

    [Test]
    public async Task ElementCollectionTest()
    {
        var particle = new CompositeParticle.Builder(ParticleType.Sequence, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 10),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();
        var instance = new T1();

        await Assert.That(particle.GetCollection(T1.ElementType, data).Add(instance)).IsTrue();
        var single = await Assert.That(particle.GetCollection(T1.ElementType, data)).HasSingleItem();
        await Assert.That(single).IsSameReferenceAs(instance);
    }

    [Test]
    public async Task SingleChoice()
    {
        var particle = new CompositeParticle.Builder(ParticleType.Choice, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();

        var t1 = new T1();

        await Assert.That(particle.Set(data, t1)).IsTrue();

        var single = await Assert.That(data).HasSingleItem();

        await Assert.That(single).IsSameReferenceAs(t1);
    }

    [Test]
    public async Task DoubleChoice()
    {
        var particle = new CompositeParticle.Builder(ParticleType.Choice, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new ElementParticle(T2.ElementType, 0, 1),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();

        var t1 = new T1();
        var t2 = new T2();

        await Assert.That(particle.Set(data, t1)).IsTrue();
        await Assert.That(particle.Set(data, t2)).IsTrue();

        var single = await Assert.That(data).HasSingleItem();

        await Assert.That(single).IsSameReferenceAs(t2);
    }

    [Test]
    public async Task SequenceInChoice()
    {
        var particle = new CompositeParticle.Builder(ParticleType.Choice, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new CompositeParticle.Builder(ParticleType.Sequence, 0, 1)
            {
                new ElementParticle(T2.ElementType, 0, 1),
                new ElementParticle(T3.ElementType, 0, 1),
            },
            new ElementParticle(T4.ElementType, 0, 1),
        }.Compile();
        var data = new TestOpenXmlCompositeElement();

        var t1 = new T1();
        var t2 = new T2();
        var t3 = new T3();
        var t4 = new T4();

        await Assert.That(particle.Set(data, t1)).IsTrue();
        var items = data.ToList();
        await Assert.That(items).Count().IsEqualTo(1);
        await Assert.That(items[0]).IsSameReferenceAs(t1);

        await Assert.That(particle.Set(data, t2)).IsTrue();
        var items2 = data.ToList();
        await Assert.That(items2).Count().IsEqualTo(1);
        await Assert.That(items2[0]).IsSameReferenceAs(t2);

        await Assert.That(particle.Set(data, t3)).IsTrue();
        var items3 = data.ToList();
        await Assert.That(items3).Count().IsEqualTo(2);
        await Assert.That(items3[0]).IsSameReferenceAs(t2);
        await Assert.That(items3[1]).IsSameReferenceAs(t3);

        await Assert.That(particle.Set(data, t4)).IsTrue();
        var items4 = data.ToList();
        await Assert.That(items4).Count().IsEqualTo(1);
        await Assert.That(items4[0]).IsSameReferenceAs(t4);

        await Assert.That(particle.Set(data, t3)).IsTrue();
        await Assert.That(data.ToArray()).IsEquivalentTo(new object[]
        {
            t3
        }, CollectionOrdering.Matching);
        var items5 = data.ToList();
        await Assert.That(items5).Count().IsEqualTo(1);
        await Assert.That(items5[0]).IsSameReferenceAs(t3);

        await Assert.That(particle.Set(data, t2)).IsTrue();
        var items6 = data.ToList();
        await Assert.That(items6).Count().IsEqualTo(2);
        await Assert.That(items6[0]).IsSameReferenceAs(t2);
        await Assert.That(items6[1]).IsSameReferenceAs(t3);
    }

    [Test]
    public async Task TwoSequencesInChoice()
    {
        var particle = new CompositeParticle.Builder(ParticleType.Choice, 0, 1)
        {
            new ElementParticle(T1.ElementType, 0, 1),
            new CompositeParticle.Builder(ParticleType.Sequence, 0, 1)
            {
                new ElementParticle(T2.ElementType, 0, 1),
                new ElementParticle(T3.ElementType, 0, 1),
            },
            new ElementParticle(T4.ElementType, 0, 1),
            new CompositeParticle.Builder(ParticleType.Sequence, 0, 1)
            {
                new ElementParticle(T5.ElementType, 0, 1),
                new ElementParticle(T6.ElementType, 0, 1),
            },
        }.Compile();
        var data = new TestOpenXmlCompositeElement();

        var t1 = new T1();
        var t2 = new T2();
        var t3 = new T3();
        var t4 = new T4();
        var t5 = new T5();
        var t6 = new T6();

        await Assert.That(particle.Set(data, t1)).IsTrue();
        var items = data.ToList();
        await Assert.That(items).Count().IsEqualTo(1);
        await Assert.That(items[0]).IsSameReferenceAs(t1);

        await Assert.That(particle.Set(data, t2)).IsTrue();
        var items2 = data.ToList();
        await Assert.That(items2).Count().IsEqualTo(1);
        await Assert.That(items2[0]).IsSameReferenceAs(t2);

        await Assert.That(particle.Set(data, t3)).IsTrue();
        var items3 = data.ToList();
        await Assert.That(items3).Count().IsEqualTo(2);
        await Assert.That(items3[0]).IsSameReferenceAs(t2);
        await Assert.That(items3[1]).IsSameReferenceAs(t3);

        await Assert.That(particle.Set(data, t4)).IsTrue();
        var items4 = data.ToList();
        await Assert.That(items4).Count().IsEqualTo(1);
        await Assert.That(items4[0]).IsSameReferenceAs(t4);

        await Assert.That(particle.Set(data, t5)).IsTrue();
        var items5 = data.ToList();
        await Assert.That(items5).Count().IsEqualTo(1);
        await Assert.That(items5[0]).IsSameReferenceAs(t5);

        await Assert.That(particle.Set(data, t6)).IsTrue();
        var items6 = data.ToList();
        await Assert.That(items6).Count().IsEqualTo(2);
        await Assert.That(items6[0]).IsSameReferenceAs(t5);
        await Assert.That(items6[1]).IsSameReferenceAs(t6);

        await Assert.That(particle.Set(data, t3)).IsTrue();
        var items7 = data.ToList();
        await Assert.That(items7).Count().IsEqualTo(1);
        await Assert.That(items7[0]).IsSameReferenceAs(t3);

        await Assert.That(particle.Set(data, t2)).IsTrue();
        var items8 = data.ToList();
        await Assert.That(items8).Count().IsEqualTo(2);
        await Assert.That(items8[0]).IsSameReferenceAs(t2);
        await Assert.That(items8[1]).IsSameReferenceAs(t3);
    }

    class T1() : TestOpenXmlElement(ElementType)
    {
        internal static OpenXmlSchemaType ElementType { get; } = new(new("ns", "name1"), new("ns", "CT_name1"));
    }

    class T2() : TestOpenXmlElement(ElementType)
    {
        internal static OpenXmlSchemaType ElementType { get; } = new(new("ns", "name2"), new("ns", "CT_name2"));
    }

    class T3() : TestOpenXmlElement(ElementType)
    {
        internal static OpenXmlSchemaType ElementType { get; } = new(new("ns", "name3"), new("ns", "CT_name3"));
    }

    class T4() : TestOpenXmlElement(ElementType)
    {
        internal static OpenXmlSchemaType ElementType { get; } = new(new("ns", "name4"), new("ns", "CT_name4"));
    }

    class T5() : TestOpenXmlElement(ElementType)
    {
        internal static OpenXmlSchemaType ElementType { get; } = new(new("ns", "name5"), new("ns", "CT_name5"));
    }

    class T6() : TestOpenXmlElement(ElementType)
    {
        internal static OpenXmlSchemaType ElementType { get; } = new(new("ns", "name6"), new("ns", "CT_name6"));
    }

    abstract class TestOpenXmlElement(OpenXmlSchemaType type) : OpenXmlElement
    {
        public override bool HasChildren => false;

        public override void RemoveAllChildren() => throw new NotImplementedException();

        internal override void WriteContentTo(XmlWriter w) => throw new NotImplementedException();

        private protected override void Populate(XmlReader xmlReader, OpenXmlLoadMode loadMode, OpenXmlElementContext? context) => throw new NotImplementedException();

        internal override void ConfigureMetadata(ElementMetadata.Builder builder) => builder.SetSchema(type);
    }
}

file static class CompiledParticleTestExtensions
{
    public static ParticleCollection GetCollection(this CompiledParticle compiled, OpenXmlSchemaType type, OpenXmlCompositeElement element)
        => new(type, compiled, element);

    public static CompiledParticle Compile(this CompositeParticle.Builder builder)
        => builder.Build().Compile();
}
