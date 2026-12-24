// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;

namespace DocumentFormat.OpenXml.Features.Tests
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

        private class Feature
        {
        }
    }
}
