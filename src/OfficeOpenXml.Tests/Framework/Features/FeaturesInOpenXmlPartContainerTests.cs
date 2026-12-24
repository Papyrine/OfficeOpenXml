// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System.IO;
using DocumentFormat.OpenXml.Builder;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using NSubstitute;

namespace DocumentFormat.OpenXml.Features.Tests
{
    public class FeaturesInOpenXmlPartContainerTests
    {
        private const string RelationshipType = "relationshipType";
        private const string ContentType = "content/type";
        private const string TargetExt = ".ext";

        [Test]
        public async Task FeaturesPropogateThroughContainer()
        {
            using var ms = new MemoryStream();
            using var package = Substitute.ForPartsOf<OpenXmlPackage>()
                .WithStorage(ms, PackageOpenMode.Create);

            var feature1 = new Feature();

            var part = package.AddExtendedPart(RelationshipType, ContentType, TargetExt);

            package.Features.Set(feature1);

            await Assert.That(package.Features.Get<Feature>()).IsSameReferenceAs(feature1);
            await Assert.That(part.Features.Get<Feature>()).IsSameReferenceAs(feature1);
        }

        [Test]
        public async Task FeaturesDoNotPropogateBackThroughContainer()
        {
            using var ms = new MemoryStream();
            using var package = Substitute.ForPartsOf<OpenXmlPackage>()
                .WithStorage(ms, PackageOpenMode.Create);

            var feature1 = new Feature();

            var part = package.AddExtendedPart(RelationshipType, ContentType, TargetExt);

            part.Features.Set(feature1);

            await Assert.That(package.Features.Get<Feature>()).IsNull();
            await Assert.That(part.Features.Get<Feature>()).IsSameReferenceAs(feature1);
        }

        [Test]
        public async Task FeaturesIndependentParts()
        {
            using var ms = new MemoryStream();
            using var package = Substitute.ForPartsOf<OpenXmlPackage>()
                .WithStorage(ms, PackageOpenMode.Create);

            var part1 = package.AddExtendedPart(RelationshipType, ContentType, TargetExt);
            var feature1 = new Feature();
            part1.Features.Set(feature1);

            var feature2 = new Feature();
            var part2 = package.AddExtendedPart(RelationshipType, ContentType, TargetExt);
            part2.Features.Set(feature2);

            await Assert.That(package.Features.Get<Feature>()).IsNull();
            await Assert.That(part1.Features.Get<Feature>()).IsSameReferenceAs(feature1);
            await Assert.That(part2.Features.Get<Feature>()).IsSameReferenceAs(feature2);
        }

        [Test]
        public async Task FeaturesIndependentPartsReadFromPackage()
        {
            using var ms = new MemoryStream();
            using var package = Substitute.ForPartsOf<OpenXmlPackage>()
                .WithStorage(ms, PackageOpenMode.Create);

            var part1 = package.AddExtendedPart(RelationshipType, ContentType, TargetExt);
            var feature1 = new Feature();
            part1.Features.Set(feature1);

            var feature2 = new Feature();
            package.Features.Set(feature2);

            var part2 = package.AddExtendedPart(RelationshipType, ContentType, TargetExt);

            await Assert.That(package.Features.Get<Feature>()).IsSameReferenceAs(feature2);
            await Assert.That(part1.Features.Get<Feature>()).IsSameReferenceAs(feature1);
            await Assert.That(part2.Features.Get<Feature>()).IsSameReferenceAs(feature2);
        }

        [Test]
        public async Task ElementGetReadonlyFeatures()
        {
            var element = Substitute.ForPartsOf<OpenXmlElement>();

            await Assert.That(element.Features).IsNotNull();
            await Assert.That(element.Features.IsReadOnly).IsTrue();
            await Assert.That(element.Features).IsSameReferenceAs(element.Features);
        }

        [Test]
        public async Task ElementGetFromPart()
        {
            var element = new Body();

            using var ms1 = new MemoryStream();
            using var package1 = WordprocessingDocument.Create(ms1, WordprocessingDocumentType.Document);

            var part1 = package1.AddMainDocumentPart();
            var feature1 = new Feature();
            part1.Features.Set(feature1);
            part1.Document = new();
            part1.Document.AddChild(element);

            await Assert.That(element.Features.Get<Feature>()).IsSameReferenceAs(feature1);

            // Remove element from tree
            element.Remove();
            await Assert.That(element.Features.Get<Feature>()).IsNull();

            // Change part element is in
            using var ms2 = new MemoryStream();
            using var package2 = WordprocessingDocument.Create(ms2, WordprocessingDocumentType.Document);

            var part2 = package2.AddMainDocumentPart();
            var feature2 = new Feature();
            part2.Features.Set(feature2);
            part2.Document = new();
            part2.Document.AddChild(element);

            await Assert.That(element.Features.Get<Feature>()).IsSameReferenceAs(feature2);
        }

        private class Feature
        {
        }
    }
}
