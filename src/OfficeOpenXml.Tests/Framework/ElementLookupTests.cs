// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using System.Linq;
using System.Reflection;
using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Framework.Metadata;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Tests;
using static DocumentFormat.OpenXml.Framework.Tests.TestUtility;

namespace DocumentFormat.OpenXml.Framework.Tests
{
    public class ElementLookupTests
    {
        [Test]
        public async Task BuiltInOpenXmlElements()
        {
            var elements = GetBuiltIn();
#if DEBUG
            TestOutput.WriteObjectToTempFile("built in elements", elements);
#endif
            var expected = Deserialize<LookupData[]>("ElementChildren.json");
            var actual = GetBuiltIn().ToArray();

            await Assert.That(actual).IsEquivalentTo(expected!, CollectionOrdering.Matching);
        }

        [Test]
        public async Task VerifyTypedRootsCanBeCreatedWord()
        {
            // Arrange
            using var word = WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
            using var excel = SpreadsheetDocument.Create(new MemoryStream(), SpreadsheetDocumentType.Workbook);
            using var ppt = PresentationDocument.Create(new MemoryStream(), PresentationDocumentType.Presentation);

            var feature = new CompositeRootElementFeature(word, excel, ppt);
            var allTypedParts = typeof(WordprocessingDocument).Assembly
                .GetTypes()
                .Where(t => !t.IsAbstract && typeof(OpenXmlPartRootElement).IsAssignableFrom(t))
                .ToList();

            await Assert.That(allTypedParts.Count).IsEqualTo(103);

            // Act/Assert
            foreach (var rootType in allTypedParts)
            {
#nullable disable
                var root = ((OpenXmlElement)Activator.CreateInstance(rootType))!;
#nullable enable
                await Assert.That(feature.TryCreate(root.QName, out var created)).IsTrue();
                await Assert.That(created!.GetType()).IsEqualTo(rootType);
            }
        }

        [Test]
        public async Task DumpBuiltInOpenXmlElements()
        {
            // This should align with the text in ElementChildren.json
            var expected = Serialize(GetBuiltIn());

            await Assert.That(expected).IsNotNull();
        }

        private static readonly Type[] TypesFromFramework = new[]
        {
            typeof(OpenXmlPartRootElement),
            typeof(AlternateContent),
            typeof(AlternateContentChoice),
            typeof(AlternateContentFallback),
            typeof(OpenXmlMiscNode),
            typeof(OpenXmlUnknownElement),
        };

        private static IEnumerable<LookupData> GetBuiltIn() => typeof(SpreadsheetDocument).GetTypeInfo().Assembly.GetTypes()
                .Where(t => !t.GetTypeInfo().IsAbstract && typeof(OpenXmlElement).GetTypeInfo().IsAssignableFrom(t))
                .Concat(TypesFromFramework)
                .Distinct()
                .OrderBy(type => type.FullName, StringComparer.Ordinal)
                .Select(type => new LookupData(type));

        private sealed class CompositeRootElementFeature : IRootElementFeature
        {
            private readonly IRootElementFeature[] _features;

            public CompositeRootElementFeature(params OpenXmlPackage[] package) =>
                _features = package.Select(p => p.Features.GetRequired<IRootElementFeature>()).ToArray();

            public bool TryCreate(in OpenXmlQualifiedName qname, [NotNullWhen(true)] out OpenXmlElement? element)
            {
                foreach (var feature in _features)
                {
                    if (feature.TryCreate(qname, out element))
                    {
                        return true;
                    }
                }

                element = null;
                return false;
            }
        }

        private class LookupData : IEquatable<LookupData>
        {
            public LookupData()
            {
            }

            public LookupData(Type type)
            {
                Element = type.FullName;

                ElementFactoryCollection GetLookup()
                {
                    if (type.GetConstructor(Cached.Array<Type>()) is not null)
                    {
#nullable disable
                        var instance = (OpenXmlElement)Activator.CreateInstance(type);
#nullable enable
                        return instance!.Metadata.Children;
                    }
                    else
                    {
                        return ElementFactoryCollection.Empty;
                    }
                }

                Children = GetLookup().Elements.Select(t => new OpenXmlTypeProxy(t.Type));
            }

            public string? Element { get; set; }

            public IEnumerable<OpenXmlTypeProxy>? Children { get; set; }

            public override bool Equals(object? obj) => Equals(obj as LookupData);

            public bool Equals(LookupData? other)
            {
                if ((other is null) || (other.Children is null) || (Children is null))
                {
                    return false;
                }

                if (!string.Equals(Element, other.Element, StringComparison.Ordinal) || !Children.SequenceEqual(other.Children))
                {
                    var c1 = Children.ToList();
                    var c2 = other.Children.ToList();
                    System.Diagnostics.Debugger.Break();
                }

                return string.Equals(Element, other.Element, StringComparison.Ordinal)
                    && Children.SequenceEqual(other.Children);
            }

            public override int GetHashCode() => throw new NotImplementedException();
        }

        private class OpenXmlTypeProxy : IEquatable<OpenXmlTypeProxy>
        {
            public OpenXmlTypeProxy()
            {
            }

            public OpenXmlTypeProxy(OpenXmlSchemaType type)
            {
                Name = type.Name;
                Type = type.Type;
            }

            public OpenXmlQualifiedName Name { get; set; }

            public OpenXmlQualifiedName Type { get; set; }

            public bool Equals(OpenXmlTypeProxy? other) => other is not null && Name.Equals(other.Name) && Type.Equals(other.Type);

            public override bool Equals(object? obj) => obj is OpenXmlTypeProxy other && Equals(other);

            public override int GetHashCode() => Name.GetHashCode() ^ Type.GetHashCode();

            public override string ToString() => $"{Type}/{Name}";
        }
    }
}
