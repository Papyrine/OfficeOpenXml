// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

namespace OfficeOpenXml.Features.Tests
{
    public class FeaturesTests
    {
        [Test]
        public async Task SetAndGet()
        {
            var features = new FeatureCollection();

            await Assert.That(features.Get<Feature>()).IsNull();

            var feature1 = new Feature();

            features.Set(feature1);

            await Assert.That(features.Get<Feature>()).IsSameReferenceAs(feature1);

            features.Set(default(Feature));

            await Assert.That(features.Get<Feature>()).IsNull();
        }

        [Test]
        public async Task ParentAvailableIfNotSet()
        {
            var features1 = new FeatureCollection();
            var feature1 = new Feature();

            features1.Set(feature1);

            var features2 = new FeatureCollection(features1);

            await Assert.That(features2.Get<Feature>()).IsSameReferenceAs(feature1);
        }

        [Test]
        public async Task NestedDoesntAffectParent()
        {
            var features1 = new FeatureCollection();
            var features2 = new FeatureCollection(features1);
            var feature1 = new Feature();
            var feature2 = new Feature();

            features1.Set(feature1);
            features2.Set(feature2);

            await Assert.That(features1.Get<Feature>()).IsSameReferenceAs(feature1);
            await Assert.That(features2.Get<Feature>()).IsSameReferenceAs(feature2);
        }

        [Test]
        public async Task DefaultIsReadOnly() => await Assert.That(FeatureCollection.Default.IsReadOnly).IsTrue();

        [Test]
        public async Task EnumeratesOwnFeaturesThenDefaults()
        {
            var own = new Feature();
            var hidden = new Feature();
            var text = "text";
            var defaults = new FeatureCollection();
            defaults.Set(hidden);
            defaults.Set(text);
            var features = new FeatureCollection(defaults);
            features.Set(own);

            await Assert.That(features).IsEquivalentTo(new KeyValuePair<Type, object>[] { new(typeof(Feature), own), new(typeof(string), text) });

            // Without its own, the default shows again
            features.Set<Feature>(null);
            await Assert.That(features).IsEquivalentTo(new KeyValuePair<Type, object>[] { new(typeof(Feature), hidden), new(typeof(string), text) });
        }

        [Test]
        public async Task RevisionChangesWithFeaturesAndDefaults()
        {
            var defaults = new FeatureCollection(2);
            var features = new FeatureCollection(defaults);
            var revision = features.Revision;

            features.Set(new Feature());
            await Assert.That(features.Revision).IsGreaterThan(revision);

            revision = features.Revision;
            defaults.Set("text");
            await Assert.That(features.Revision).IsGreaterThan(revision);

            Assert.ThrowsExactly<ArgumentOutOfRangeException>(() => new FeatureCollection(-1));
        }

        [Test]
        public async Task ReadOnlyCollectionsRejectFeatures()
        {
            var features = new FeatureCollection(new FeatureCollection(), isReadOnly: true);

            Assert.ThrowsExactly<NotSupportedException>(() => features.Set(new Feature()));
            Assert.ThrowsExactly<NotSupportedException>(() => FeatureCollection.Default.Set(new Feature()));
            await Assert.That(features).IsEmpty();
        }

        /// <summary>
        /// Elements, parts and packages each have features of their own, and those of what contains them.
        /// </summary>
        [Test]
        public async Task EnumeratesFeaturesOfContainers()
        {
            using var document = OfficeOpenXml.Packaging.WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
            var part = document.AddMainDocumentPart();
            part.Document = new Wordprocessing.Document();
            document.Features.Set("package");
            part.Features.Set(new Feature());

            await Assert.That(document.Features.Select(_ => _.Key)).Contains(typeof(string)).And.DoesNotContain(typeof(Feature));
            await Assert.That(part.Features.Select(_ => _.Key)).Contains(typeof(string)).And.Contains(typeof(Feature));
            await Assert.That(part.Document.Features.Select(_ => _.Key)).Contains(typeof(string)).And.Contains(typeof(Feature));
        }

        class Feature
        {
        }
    }
}
