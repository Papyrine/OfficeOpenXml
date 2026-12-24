// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.Json;
using System.Text.Json.Serialization;
using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Framework;
using DocumentFormat.OpenXml.Framework.Tests;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Packaging.Tests;
using NSubstitute;

namespace DocumentFormat.OpenXml.Tests
{
    public class PartConstraintRuleTests
    {
        private static readonly HashSet<Type> _abstractOpenXmlParts = new HashSet<Type>
        {
            typeof(OpenXmlPart),
            typeof(ExtendedPart),
            typeof(StylesPart),
            typeof(CustomUIPart),
        };

        [Test]
        public async Task AllExpectedParts()
        {
            var fromFramework = new[] { typeof(ExtendedPart), typeof(OpenXmlPart) };
            var actual = typeof(SpreadsheetDocument)
                .GetTypeInfo()
                .Assembly
                .DefinedTypes
                .Where(t => t != typeof(OpenXmlPart))
                .Concat(fromFramework)
                .Distinct()
                .Where(t => typeof(OpenXmlPart).GetTypeInfo().IsAssignableFrom(t))
                .Select(t => t.FullName)
                .OrderBy(v => v, StringComparer.Ordinal)
                .ToList();

            var expected = _cachedConstraintData.Value
                .Select(v => v.Key)
                .Concat(_abstractOpenXmlParts.Select(t => t.FullName))
                .OrderBy(v => v, StringComparer.Ordinal)
                .ToList();

            var missing = expected.Except(actual);
            var added = actual.Except(expected);

            await Assert.That(missing).IsEmpty();
            await Assert.That(added).IsEmpty();
        }

        [MethodDataSource(nameof(GetParts))]
        [Test]
        public async Task ValidatePart(Type partType)
        {
            var part = InitializePart(partType);

            // If there are added parts, PartConstraintData.json needs to be updated with the new part's data and relationship.
            var expectedConstraints = GetConstraintData(part);
            var constraints = part.Features.GetRequired<IPartConstraintFeature>();

            var targets = part.Features.GetRequired<ITargetFeature>();

            await Assert.That(part.IsContentTypeFixed).IsEqualTo(expectedConstraints.IsContentTypeFixed);
            await Assert.That(part.RelationshipType).IsEqualTo(expectedConstraints.RelationshipType);
            await Assert.That(targets.Extension).IsEqualTo(expectedConstraints.TargetFileExtension);
            await Assert.That(targets.Name).IsEqualTo(expectedConstraints.TargetName);
            await Assert.That(targets.Path).IsEqualTo(expectedConstraints.TargetPath);

            if (part.IsContentTypeFixed)
            {
                await Assert.That(part.ContentType).IsEqualTo(expectedConstraints.ContentType);
            }

            await Assert.That(expectedConstraints.Parts).IsNotNull();

            TestOutput.WriteObjectToTempFile("expected constraints", expectedConstraints.Parts.OrderBy(p => p.RelationshipType));
            TestOutput.WriteObjectToTempFile("actual constraints", constraints.Rules.OrderBy(p => p.RelationshipType).Select(p => new PartConstraintRule2(p)));

            await Assert.That(constraints.Rules.OrderBy(p => p.RelationshipType).Select(p => new PartConstraintRule2(p))).IsEquivalentTo(expectedConstraints.Parts.OrderBy(p => p.RelationshipType), CollectionOrdering.Matching);
        }

        [Test]
        public async Task ExportData()
        {
            var result = GetParts()
                .Select(InitializePart)
                .Select(t =>
                {
                    var targets = t.Features.GetRequired<ITargetFeature>();

                    return new
                    {
                        Name = t.GetType().FullName,
                        ContentType = t.IsContentTypeFixed ? t.ContentType : null,
                        IsContentTypeFixed = t.IsContentTypeFixed,
                        RelationshipType = t.RelationshipType,
                        TargetFileExtension = targets.Extension,
                        TargetName = targets.Name,
                        TargetPath = targets.Path,
                        Parts = t.Features.GetRequired<IPartConstraintFeature>().Rules,
                    };
                })
                .OrderBy(d => d.Name, StringComparer.Ordinal);

            var output = TestOutput.WriteObjectToTempFile("typed parts", result);

            using (var expectedStream = typeof(ParticleTests).GetTypeInfo().Assembly.GetManifestResourceStream("DocumentFormat.OpenXml.Tests.Packaging.data.PartConstraintData.json"))
            using (var actualStream = new FileStream(output, FileMode.Open, FileAccess.Read))
            {
                await TestUtility.ValidateJsonFileContentsAreEqual(expectedStream!, actualStream);
            }
        }

        public static IEnumerable<Type> GetParts() => typeof(SpreadsheetDocument)
            .GetTypeInfo()
            .Assembly
            .GetTypes()
            .Where(t => !t.IsAbstract)
            .Where(typeof(OpenXmlPart).IsAssignableFrom)
            .Where(a => !_abstractOpenXmlParts.Contains(a));

        private static OpenXmlPart InitializePart(Type type)
        {
            var part = (OpenXmlPart)Activator.CreateInstance(type, true)!;

            var appType = Substitute.For<IApplicationTypeFeature>();
            appType.Type.Returns(ApplicationType.None);

            part!.Features.Set(appType);

            return part;
        }

        private static ConstraintData GetConstraintData(OpenXmlPart part) => _cachedConstraintData.Value[part.GetType().FullName!];

        private static readonly Lazy<Dictionary<string, ConstraintData>> _cachedConstraintData = new(() =>
        {
            var names = typeof(PartConstraintRuleTests).GetTypeInfo().Assembly.GetManifestResourceNames();

            // If there are added parts, PartConstraintData.json needs to be updated with the new part's data and relationship.
            using (var stream = typeof(PartConstraintRuleTests).GetTypeInfo().Assembly.GetManifestResourceStream("DocumentFormat.OpenXml.Tests.Packaging.data.PartConstraintData.json"))
            using (var reader = new StreamReader(stream!))
            {
#nullable disable
                var options = new JsonSerializerOptions
                {
                    Converters =
                    {
                        new JsonStringEnumConverter(),
                    },
                };

                return JsonSerializer.Deserialize<ConstraintData[]>(reader.ReadToEnd(), options)
                    .ToDictionary(t => t.Name, StringComparer.Ordinal);
#nullable enable
            }
        });

#pragma warning disable CA1812
        private class ConstraintData
        {
            public string? Name { get; set; }

            public string? ContentType { get; set; }

            public bool IsContentTypeFixed { get; set; }

            public string? RelationshipType { get; set; }

            public string? TargetFileExtension { get; set; }

            public string? TargetName { get; set; }

            public string? TargetPath { get; set; }

            public PartConstraintRule2[]? Parts { get; set; }
        }
#pragma warning restore CA1712

        private class PartConstraintRule2
        {
            public string? RelationshipType { get; set; }

            public string? ContentType { get; set; }

            public bool MinOccursIsNonZero { get; set; }

            public bool MaxOccursGreatThanOne { get; set; }

            public FileFormatVersions FileFormat { get; set; }

            public PartConstraintRule2()
            {
            }

            public PartConstraintRule2(PartConstraintRule rule)
            {
                FileFormat = rule.FileFormat;
                MaxOccursGreatThanOne = rule.MaxOccursGreatThanOne;
                MinOccursIsNonZero = rule.MinOccursIsNonZero;
                RelationshipType = rule.RelationshipType;
                ContentType = rule.ContentType;
            }

            public override bool Equals(object? obj)
            {
                if (obj is PartConstraintRule2 other)
                {
                    return string.Equals(RelationshipType, other.RelationshipType, StringComparison.Ordinal)
                        && string.Equals(ContentType, other.ContentType, StringComparison.Ordinal)
                        && MinOccursIsNonZero == other.MinOccursIsNonZero
                        && MaxOccursGreatThanOne == other.MaxOccursGreatThanOne
                        && FileFormat == other.FileFormat;
                }

                return false;
            }

            public override int GetHashCode()
            {
                const int HashMultiplier = 31;

                unchecked
                {
                    var hash = 17;
                    hash = (hash * HashMultiplier) + StringComparer.Ordinal.GetHashCode(RelationshipType!);
                    hash = (hash * HashMultiplier) + StringComparer.Ordinal.GetHashCode(ContentType!);
                    hash = (hash * HashMultiplier) + MinOccursIsNonZero.GetHashCode();
                    hash = (hash * HashMultiplier) + MaxOccursGreatThanOne.GetHashCode();
                    hash = (hash * HashMultiplier) + FileFormat.GetHashCode();
                    return hash;
                }
            }
        }
    }
}
