// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.Json;
using System.Text.Json.Serialization;
using DocumentFormat.OpenXml.Framework;
using DocumentFormat.OpenXml.Framework.Tests;
using DocumentFormat.OpenXml.Validation.Schema;

namespace DocumentFormat.OpenXml.Packaging.Tests
{
    public class ParticleTests
    {
        private readonly OpenXmlSchemaType _type = new(new OpenXmlQualifiedName("Test", "http://test.com"), new OpenXmlQualifiedName("Test", "http://test.com"));

        public static IEnumerable<FileFormatVersions> Versions() => FileFormatVersionExtensions.AllVersions;

        [Test]
        public async Task RequireFilter()
        {
            var particle = new CompositeParticle.Builder(ParticleType.Sequence, 1, 1, requireFilter: true)
            {
                new CompositeParticle(ParticleType.Group,  1, 1),
                new CompositeParticle(ParticleType.Group,  1, 2, version: FileFormatVersions.Office2010),
            }.Build();

            var built2007 = (await Assert.That(particle.Build(FileFormatVersions.Office2007)).IsTypeOf<CompositeParticle>())!;

            await Assert.That(built2007).IsNotSameReferenceAs(particle);

            var result2007 = await Assert.That(built2007.ChildrenParticles).HasSingleItem();

            await Assert.That(result2007.ParticleType).IsEqualTo(ParticleType.Group);
            await Assert.That(result2007.MaxOccurs).IsEqualTo(1);

            var built2010 = (await Assert.That(particle.Build(FileFormatVersions.Office2010)).IsTypeOf<CompositeParticle>())!;

            await Assert.That(built2010).IsNotSameReferenceAs(particle);

            var result2010 = await Assert.That(built2010.ChildrenParticles).HasSingleItem();

            await Assert.That(result2010.ParticleType).IsEqualTo(ParticleType.Group);
            await Assert.That(result2010.MaxOccurs).IsEqualTo(2);
        }

        [Test]
        public async Task CompositeSequenceVersion()
        {
            var particle = new CompositeParticle.Builder(ParticleType.Sequence, 1, 1)
            {
                new ElementParticle(_type, 1, 1),
                new AnyParticle(1, 1, version: FileFormatVersions.Office2010),
                new AnyParticle(0, 1, 1),
            }.Build();

            var built2007 = (await Assert.That(particle.Build(FileFormatVersions.Office2007)).IsTypeOf<CompositeParticle>())!;

            await Assert.That(built2007).IsNotSameReferenceAs(particle);

            var items = built2007.ChildrenParticles.ToList();
            await Assert.That(items).Count().IsEqualTo(2);
            await Assert.That(particle.ChildrenParticles[0]).IsSameReferenceAs(items[0]);
            await Assert.That(particle.ChildrenParticles[2]).IsSameReferenceAs(items[1]);

            var built2010 = (await Assert.That(particle.Build(FileFormatVersions.Office2010)).IsTypeOf<CompositeParticle>())!;

            await Assert.That(built2010).IsNotSameReferenceAs(particle);

            var items2 = built2010.ChildrenParticles.ToList();
            await Assert.That(items2).Count().IsEqualTo(3);
            await Assert.That(particle.ChildrenParticles[0]).IsSameReferenceAs(items2[0]);
            await Assert.That(particle.ChildrenParticles[1]).IsSameReferenceAs(items2[1]);
            await Assert.That(particle.ChildrenParticles[2]).IsSameReferenceAs(items2[2]);
        }

        [Test]
        public async Task CompositeSequenceMultipleVersion()
        {
            var particle = new CompositeParticle.Builder(ParticleType.Sequence, 1, 1)
            {
                new ElementParticle(_type, 1, 1),
                new ElementParticle(_type, 1, 1, version: FileFormatVersions.Office2010),
                new AnyParticle(0, 1, 1),
            }.Build();

            var built2007 = (await Assert.That(particle.Build(FileFormatVersions.Office2007)).IsTypeOf<CompositeParticle>())!;

            await Assert.That(built2007).IsNotSameReferenceAs(particle);

            var items = built2007.ChildrenParticles.ToList();
            await Assert.That(items).Count().IsEqualTo(2);
            await Assert.That(particle.ChildrenParticles[0]).IsSameReferenceAs(items[0]);
            await Assert.That(particle.ChildrenParticles[2]).IsSameReferenceAs(items[1]);

            var built2010 = (await Assert.That(particle.Build(FileFormatVersions.Office2010)).IsTypeOf<CompositeParticle>())!;

            await Assert.That(built2010).IsNotSameReferenceAs(particle);

            var items2 = built2010.ChildrenParticles.ToList();
            await Assert.That(items2).Count().IsEqualTo(2);
            await Assert.That(particle.ChildrenParticles[1]).IsSameReferenceAs(items2[0]);
            await Assert.That(particle.ChildrenParticles[2]).IsSameReferenceAs(items2[1]);
        }

        [MethodDataSource(nameof(Versions))]
        [Test]
        public async Task CompositeSequenceNoVersion(FileFormatVersions version)
        {
            var particle = new CompositeParticle.Builder(ParticleType.Sequence, 1, 1)
            {
                new ElementParticle(_type, 1, 1),
                new AnyParticle(1, 1),
                new AnyParticle(0, 1, 1),
            }.Build();

            var built = (await Assert.That(particle.Build(version)).IsTypeOf<CompositeParticle>())!;

            await Assert.That(built).IsNotSameReferenceAs(particle);

            var items = built.ChildrenParticles.ToList();
            await Assert.That(items).Count().IsEqualTo(3);
            await Assert.That(particle.ChildrenParticles[0]).IsSameReferenceAs(items[0]);
            await Assert.That(particle.ChildrenParticles[1]).IsSameReferenceAs(items[1]);
            await Assert.That(particle.ChildrenParticles[2]).IsSameReferenceAs(items[2]);
        }

        [MethodDataSource(nameof(Versions))]
        [Test]
        public async Task ElementParticleBuildSame(FileFormatVersions version)
        {
            var particle = new ElementParticle(_type, 1, 1);

            await Assert.That(particle.Build(version)).IsSameReferenceAs(particle);
        }

        [MethodDataSource(nameof(Versions))]
        [Test]
        public async Task AnyParticleBuildSame(FileFormatVersions version)
        {
            var particle = new AnyParticle(1, 1);

            await Assert.That(particle.Build(version)).IsSameReferenceAs(particle);
        }

        [Test]
        public async Task ValidateExpectedParticles()
        {
            var exclude = new HashSet<Type>
            {
                typeof(OpenXmlUnknownElement),
                typeof(OpenXmlMiscNode),
            };

            var elements = typeof(SpreadsheetDocument).GetTypeInfo().Assembly.GetTypes()
                .Where(t => !t.GetTypeInfo().IsAbstract && typeof(OpenXmlElement).IsAssignableFrom(t))
                .Where(t => !exclude.Contains(t));

            var constraints = new Dictionary<Type, VersionCollection<ParticleConstraint>>();

            foreach (var version in FileFormatVersionExtensions.AllVersions)
            {
                foreach (var type in elements)
                {
                    var constructor = type.GetConstructor(Cached.Array<Type>());

                    if (constructor is not null)
                    {
                        var element = (OpenXmlElement)Activator.CreateInstance(type)!;

                        if (version.AtLeast(element!.InitialVersion))
                        {
                            var constraint = element.Metadata.Particle?.Particle?.Build(version);

                            if (constraint is not null)
                            {
                                if (constraints.TryGetValue(type, out var current))
                                {
                                    current.Add(version, constraint);
                                }
                                else
                                {
                                    constraints.Add(type, new VersionCollection<ParticleConstraint> { { version, constraint } });
                                }
                            }
                        }
                    }
                }
            }

            await AssertEqual(constraints);
        }

        private async Task AssertEqual(Dictionary<Type, VersionCollection<ParticleConstraint>> constraints)
        {
            var options = new JsonSerializerOptions
            {
                WriteIndented = true,
                DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingDefault,
                PropertyNamingPolicy = null,
                Converters =
                {
                    new JsonStringEnumConverter(),
                    new TypeNameConverter(),
                    new QNameConverter(),
                    new ParticleConstraintConverter(),
                },
            };

            var tmp = Path.GetTempFileName();

            Console.WriteLine($"Writing output to {tmp}");
            Console.WriteLine(@"Expected output in data\Particles.json");

            using (var fs = File.OpenWrite(tmp))
            {
                fs.SetLength(0);

                var orderedData = constraints.OrderBy(t => t.Key.FullName, StringComparer.Ordinal);

                using var writer = new Utf8JsonWriter(fs, new JsonWriterOptions
                {
                    Indented = true,
                    IndentSize = 1,
                });

                JsonSerializer.Serialize(writer, orderedData, options);
            }

            using (var expectedStream = typeof(ParticleTests).GetTypeInfo().Assembly.GetManifestResourceStream("DocumentFormat.OpenXml.Tests.Packaging.data.Particles.json"))
            using (var actualStream = File.OpenRead(tmp))
            {
                await Assert.That(expectedStream).IsNotNull();
                await TestUtility.ValidateJsonFileContentsAreEqual(expectedStream, actualStream);
            }
        }

        private class VersionCollection<T> : IEnumerable<KeyValuePair<FileFormatVersions, T>>
        {
            private readonly List<KeyValuePair<FileFormatVersions, T>> _dic = new List<KeyValuePair<FileFormatVersions, T>>();

            public VersionCollection()
            {
            }

            public VersionCollection(IEnumerable<KeyValuePair<FileFormatVersions, T>> items)
            {
                foreach (var item in items)
                {
                    Add(item.Key, item.Value);
                }
            }

            public void Add(FileFormatVersions key, T value)
            {
                foreach (var entry in _dic)
                {
                    if (entry.Value!.Equals(value))
                    {
                        _dic.Remove(entry);
                        _dic.Insert(0, new KeyValuePair<FileFormatVersions, T>(entry.Key | key, value));
                        return;
                    }
                }

                _dic.Add(new KeyValuePair<FileFormatVersions, T>(key, value));
            }

            public IEnumerator<KeyValuePair<FileFormatVersions, T>> GetEnumerator() => _dic.GetEnumerator();

            IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
        }

        private sealed class TypeNameConverter : JsonConverter<Type>
        {

            public override Type? Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options) => throw new NotImplementedException();

            public override void Write(Utf8JsonWriter writer, Type value, JsonSerializerOptions options) => writer.WriteStringValue(value.FullName);
        }

        private sealed class QNameConverter : JsonConverter<OpenXmlQualifiedName>
        {
            public override OpenXmlQualifiedName Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options) => throw new NotImplementedException();

            public override void Write(Utf8JsonWriter writer, OpenXmlQualifiedName value, JsonSerializerOptions options) => writer.WriteStringValue(value.ToString());
        }

        private sealed class ParticleConstraintConverter : JsonConverter<ParticleConstraint>
        {
            public override ParticleConstraint? Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options) => throw new NotImplementedException();

            public override void Write(Utf8JsonWriter writer, ParticleConstraint value, JsonSerializerOptions options)
            {
                writer.WriteStartObject();

                // Get all public properties from the type
                var type = value.GetType();
                var allProperties = type.GetProperties(BindingFlags.Public | BindingFlags.Instance)
                    .Where(p => p.CanRead && p.GetIndexParameters().Length == 0);

                var propertiesToWrite = new List<(string Name, object? Value, bool ShouldWrite)>();

                foreach (var prop in allProperties)
                {
                    var propName = prop.Name;
                    var propValue = prop.GetValue(value);

                    // Ignore certain properties
                    if (propName == nameof(ParticleConstraint.Version) ||
                        propName == "RequireFilter" ||
                        propName == "ParticleValidator" ||
                        propName == "UnboundedMaxOccurs" ||
                        propName == "CanOccursMoreThanOne")
                    {
                        continue;
                    }

                    // Handle MinOccurs and MaxOccurs - only include if not default value of 1
                    if (propName == nameof(ParticleConstraint.MinOccurs) || propName == nameof(ParticleConstraint.MaxOccurs))
                    {
                        if (propValue is int intValue && intValue != 1)
                        {
                            propertiesToWrite.Add((propName, propValue, true));
                        }

                        continue;
                    }

                    // Handle ChildrenParticles - only include if not empty
                    if (propName == "ChildrenParticles")
                    {
                        if (value is CompositeParticle composite && composite.ChildrenParticles.Any())
                        {
                            propertiesToWrite.Add((propName, composite.ChildrenParticles, true));
                        }

                        continue;
                    }

                    // Handle NamespaceValue - only include if not the default (Any = 0)
                    if (propName == "NamespaceValue")
                    {
                        if (propValue != null && Convert.ToInt32(propValue) != 0)
                        {
                            propertiesToWrite.Add((propName, propValue, true));
                        }

                        continue;
                    }

                    // For ElementParticle, don't include ParticleType
                    if (value is ElementParticle && propName == nameof(ParticleConstraint.ParticleType))
                    {
                        continue;
                    }

                    // Include all other properties
                    if (propValue != null)
                    {
                        propertiesToWrite.Add((propName, propValue, true));
                    }
                }

                // Sort properties alphabetically and write them
                foreach (var (name, propValue, shouldWrite) in propertiesToWrite.OrderBy(p => p.Name))
                {
                    if (shouldWrite && propValue != null)
                    {
                        writer.WritePropertyName(name);
                        JsonSerializer.Serialize(writer, propValue, propValue.GetType(), options);
                    }
                }

                writer.WriteEndObject();
            }
        }
    }
}
