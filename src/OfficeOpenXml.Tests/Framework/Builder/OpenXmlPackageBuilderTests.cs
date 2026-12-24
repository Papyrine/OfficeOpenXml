// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System.Collections.Generic;
using System.Linq;
using DocumentFormat.OpenXml.Builder;
using DocumentFormat.OpenXml.Packaging;

namespace DocumentFormat.OpenXml.Framework.Tests.Builder;

public class OpenXmlPackageBuilderTests
{
    [Test]
    public async Task NoConfigureCalls()
    {
        // Arrange
        var factory = new Builder()
            .Build();

        // Act
        var result = factory.Open();

        // Arrange
        await Assert.That(result).IsNotNull();
    }

    [Test]
    public async Task SingleConfigureCall()
    {
        // Arrange
        var builder = new Builder();

        // Act
        var result = builder
            .Use(package => Add(package, 1))
            .Build()
            .Open();

        // Arrange
        await Assert.That(new[] { 1 }).IsEquivalentTo(GetList(result), CollectionOrdering.Matching);
    }

    [Test]
    public async Task TwoConfigureCalls()
    {
        // Arrange
        var builder = new Builder();

        // Act
        var result = builder
            .Use(package => Add(package, 1))
            .Use(package => Add(package, 2))
            .Build()
            .Open();

        // Arrange
        await Assert.That(new[] { 1, 2 }).IsEquivalentTo(GetList(result), CollectionOrdering.Matching);
    }

    [Test]
    public async Task CallBeforeAndAfter()
    {
        // Arrange
        var builder = new Builder();

        // Act
        var result = builder
            .Use((package, next) =>
            {
                Add(package, 1);
                next(package);
                Add(package, 4);
            })
            .Use((package, next) =>
            {
                Add(package, 2);
                next(package);
                Add(package, 3);
            })
            .Build()
            .Open();

        // Arrange
        await Assert.That(new[] { 1, 2, 3, 4 }).IsEquivalentTo(GetList(result), CollectionOrdering.Matching);
    }

    [Test]
    public async Task Branching()
    {
        // Arrange
        var builder1 = new Builder();

        // Act
        builder1
            .Use((package, next) =>
            {
                Add(package, 1);
                next(package);
                Add(package, 2);
            })
            .Use((package, next) =>
            {
                Add(package, 3);
                next(package);
                Add(package, 4);
            });

        var builder2 = builder1.Clone()
            .Use((package, next) =>
            {
                Add(package, 5);
                next(package);
                Add(package, 6);
            });

        // Arrange
        await Assert.That(new[] { 1, 3, 5, 6, 4, 2 }).IsEquivalentTo(GetList(builder2.Build().Open()), CollectionOrdering.Matching);
        await Assert.That(new[] { 1, 3, 4, 2 }).IsEquivalentTo(GetList(builder1.Build().Open()), CollectionOrdering.Matching);
        await Assert.That(new[] { 1, 3, 5, 6, 4, 2 }).IsEquivalentTo(GetList(builder2.Build().Open()), CollectionOrdering.Matching);
    }

    [Test]
    public async Task Cloning()
    {
        // Arrange
        var builder = new Builder()
            .Use((package, next) =>
            {
                Add(package, 1);
                next(package);
                Add(package, 2);
            })
            .Use((package, next) =>
            {
                Add(package, 3);
                next(package);
                Add(package, 4);
            });

        // Act
        var package = builder.Build().Open();
        var cloned = package.Clone();

        // Arrange
        await Assert.That(new[] { 1, 3, 4, 2 }).IsEquivalentTo(GetList(package), CollectionOrdering.Matching);
        await Assert.That(new[] { 1, 3, 4, 2 }).IsEquivalentTo(GetList(cloned), CollectionOrdering.Matching);
    }

    [Test]
    public async Task BranchingWithChangesToOriginal()
    {
        // Arrange
        var builder1 = new Builder();

        // Act
        builder1
            .Use((package, next) =>
            {
                Add(package, 1);
                next(package);
                Add(package, 2);
            })
            .Use((package, next) =>
            {
                Add(package, 3);
                next(package);
                Add(package, 4);
            });

        var builder2 = builder1.Clone();

        builder1
            .Use((package, next) =>
            {
                Add(package, 7);
                next(package);
                Add(package, 8);
            });

        builder2
            .Use((package, next) =>
            {
                Add(package, 5);
                next(package);
                Add(package, 6);
            });

        var factory1 = builder1.Build();
        var factory2 = builder2.Build();

        // Arrange
        await Assert.That(new[] { 1, 3, 5, 6, 4, 2 }).IsEquivalentTo(GetList(factory2.Open()), CollectionOrdering.Matching);
        await Assert.That(new[] { 1, 3, 7, 8, 4, 2 }).IsEquivalentTo(GetList(factory1.Open()), CollectionOrdering.Matching);
        await Assert.That(new[] { 1, 3, 5, 6, 4, 2 }).IsEquivalentTo(GetList(factory2.Open()), CollectionOrdering.Matching);
    }

    [Test]
    public async Task TwoWayBranching()
    {
        // Arrange
        var builder1 = new Builder();

        // Act
        builder1
            .Use((package, next) =>
            {
                Add(package, 1);
                next(package);
                Add(package, 2);
            })
            .Use((package, next) =>
            {
                Add(package, 3);
                next(package);
                Add(package, 4);
            });

        var builder2 = builder1.Clone()
            .Use((package, next) =>
            {
                Add(package, 5);
                next(package);
                Add(package, 6);
            });

        var builder3 = builder1.Clone()
            .Use((package, next) =>
            {
                Add(package, 7);
                next(package);
                Add(package, 8);
            });

        // Arrange
        await Assert.That(new[] { 1, 3, 4, 2 }).IsEquivalentTo(GetList(builder1.Build().Open()), CollectionOrdering.Matching);
        await Assert.That(new[] { 1, 3, 5, 6, 4, 2 }).IsEquivalentTo(GetList(builder2.Build().Open()), CollectionOrdering.Matching);
        await Assert.That(new[] { 1, 3, 7, 8, 4, 2 }).IsEquivalentTo(GetList(builder3.Build().Open()), CollectionOrdering.Matching);
    }

    private static IEnumerable<int> GetList(OpenXmlPackage package)
        => package.Features.Get<List<int>>() ?? Enumerable.Empty<int>();

    private static void Add(OpenXmlPackage package, int value)
    {
        if (package.Features.Get<List<int>>() is { } existing)
        {
            existing.Add(value);
        }
        else
        {
            package.Features.Set(new List<int> { value });
        }
    }

    private sealed class Builder : OpenXmlPackageBuilder<TestPackage>
    {
        public Builder(Builder? other = null)
            : base(other)
        {
        }

        public override IPackageBuilder<TestPackage> Clone() => new Builder(this);

        public override TestPackage Create() => new();
    }

    private sealed class TestPackage : OpenXmlPackage
    {
    }
}
