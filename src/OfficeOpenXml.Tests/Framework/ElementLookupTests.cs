// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System.Diagnostics.CodeAnalysis;
using OfficeOpenXml.Features;
using OfficeOpenXml.Packaging;
using static TestUtility;

namespace OfficeOpenXml.Framework.Tests
{
    public class ElementLookupTests
    {
        /// <summary>
        /// Every element, with the children it can have.
        /// </summary>
        [Test]
        public async Task BuiltInOpenXmlElements() =>
            await Verify(Serialize(GetBuiltIn()), "json");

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

        static readonly Type[] TypesFromFramework = new[]
        {
            typeof(OpenXmlPartRootElement),
            typeof(AlternateContent),
            typeof(AlternateContentChoice),
            typeof(AlternateContentFallback),
            typeof(OpenXmlMiscNode),
            typeof(OpenXmlUnknownElement),
        };

        static IEnumerable<LookupData> GetBuiltIn() => typeof(SpreadsheetDocument).GetTypeInfo().Assembly.GetTypes()
                .Where(t => !t.GetTypeInfo().IsAbstract && typeof(OpenXmlElement).GetTypeInfo().IsAssignableFrom(t))
                .Concat(TypesFromFramework)
                .Distinct()
                .OrderBy(type => type.FullName, StringComparer.Ordinal)
                .Select(type => new LookupData(type));

        sealed class CompositeRootElementFeature : IRootElementFeature
        {
            readonly IRootElementFeature[] _features;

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

        class LookupData
        {
            public LookupData(Type type)
            {
                Element = type.FullName;

                ElementFactoryCollection GetLookup()
                {
                    if (type.GetConstructor(Array.Empty<Type>()) is not null)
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

            public string? Element { get; }

            public IEnumerable<OpenXmlTypeProxy> Children { get; }
        }

        class OpenXmlTypeProxy
        {
            public OpenXmlTypeProxy(OpenXmlSchemaType type)
            {
                Name = type.Name;
                Type = type.Type;
            }

            public OpenXmlQualifiedName Name { get; }

            public OpenXmlQualifiedName Type { get; }
        }
    }
}
