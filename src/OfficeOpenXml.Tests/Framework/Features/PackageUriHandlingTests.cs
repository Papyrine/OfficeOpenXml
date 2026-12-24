// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.IO;
using System.IO.Packaging;
using System.Text;
using DocumentFormat.OpenXml.Builder;
using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Packaging.Builder;
using NSubstitute;

namespace DocumentFormat.OpenXml.Framework.Tests.Features;

public class PackageUriHandlingTests
{
    [Arguments((int)PackageCapabilities.MalformedUri, false)]
    [Arguments((int)PackageCapabilities.Save, true)]
    [Test]
    public async Task RequiredCapabilityCheck(int intCapabilities, bool shouldUpdate)
    {
        // Arrange
        var capabilities = (PackageCapabilities)intCapabilities;
        var features = new FeatureCollection();

        var disposable = Substitute.For<IDisposableFeature>();
        var feature = Substitute.For<IPackageFeature>();
        feature.Capabilities.Returns(capabilities);
        var filter = Substitute.For<IRelationshipFilterFeature>();

        features.Set(filter);
        features.Set(feature);
        features.Set(disposable);

        // Act
        var updatedFeatures = features.EnableUriHandling();

        // Assert
        var updatedFeature = features.GetRequired<IPackageFeature>();
        await Assert.That(updatedFeatures).IsSameReferenceAs(features);

        if (shouldUpdate)
        {
            await Assert.That(capabilities | PackageCapabilities.MalformedUri).IsEqualTo(updatedFeature.Capabilities);
            await Assert.That(updatedFeature).IsNotSameReferenceAs(feature);
        }
        else
        {
            await Assert.That(updatedFeature).IsSameReferenceAs(feature);
        }
    }

    [Test]
    public void RegisterFeatureForDisposal()
    {
        // Arrange
        var features = new FeatureCollection();

        var disposable = Substitute.For<IDisposableFeature>();
        var feature = Substitute.For<IPackageFeature>();
        feature.Capabilities.Returns(PackageCapabilities.Save);
        var filter = Substitute.For<IRelationshipFilterFeature>();

        features.Set(filter);

        features.Set(disposable);
        features.Set(feature);

        // Act
        features.EnableUriHandling();
        var newFeature = features.GetRequired<IPackageFeature>();

        // Assert
        disposable.Received(1).Register((IDisposable)newFeature);
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task ThrowsIfNotEnabled(bool isReadOnly)
    {
        // Arrange
        var features = new FeatureCollection();

        var disposable = Substitute.For<IDisposableFeature>();
        features.Set(disposable);

        var package = AddPackage(features, isReadOnly)
            .GetRequired<IPackageFeature>();
        var expected = package.Capabilities.HasFlagFast(PackageCapabilities.MalformedUri);

        // Act/Assert
        var part = package.Package.GetPart(Part1.Uri);

        if (expected)
        {
            Assert.ThrowsExactly<UriFormatException>(() => _ = part.Relationships);
        }
        else
        {
            await Assert.That(part.Relationships).IsNotNull();
        }
    }

    [Arguments(true)]
    [Arguments(false)]
    [Test]
    public async Task SinglePartMalformed(bool isReadOnly)
    {
        // Arrange
        var features = new FeatureCollection();

        var disposable = Substitute.For<IDisposableFeature>();
        features.Set(disposable);

        var package = AddPackage(features, isReadOnly)
            .EnableUriHandling()
            .GetRequired<IPackageFeature>();

        // Act
        var part = package.Package.GetPart(Part1.Uri);
        var relationships = part.Relationships;

        // Assert
        var items = relationships.ToList();
        await Assert.That(items).Count().IsEqualTo(1);
        await Assert.That(Relationship1.Id).IsEqualTo(items[0].Id);
        await Assert.That(Relationship1.Mode).IsEqualTo(items[0].TargetMode);
        await Assert.That(Relationship1.Target).IsEqualTo(items[0].TargetUri.ToString());
        await Assert.That(items[0].TargetUri.Scheme).IsEqualTo("rewritten");
    }

    [Arguments(true)]
    [Arguments(false)]
    [Test]
    public async Task SinglePartMalformedRoundtrips(bool isReadOnly)
    {
        // Arrange
        var stream = new MemoryStream();
        var features = new FeatureCollection();

        using (var disposable = new DisposableFeature())
        {
            features.Set<IDisposableFeature>(disposable);

            var package = AddPackage(features, stream, isReadOnly)
                .EnableUriHandling()
                .GetRequired<IPackageFeature>();

            // Act
            var part = package.Package.GetPart(Part1.Uri);
            _ = part.Relationships;
        }

        // Assert
        var contents = GetPartContents(stream, Part1.Uri);
        var expected = GetRelationshipContents(Relationship1);

        // The expected text takes its line endings from this source file's checkout, while System.IO.Packaging
        // writes the rewritten relationships part with Environment.NewLine, so the two need not match.
        await Assert.That(contents.Replace("\r\n", "\n")).IsEqualTo(expected.Replace("\r\n", "\n"));
    }

    private string GetPartContents(Stream stream, Uri uri)
    {
        stream.Position = 0;

        using var package = Package.Open(stream);
        var part = package.GetPart(PackUriHelper.GetRelationshipPartUri(uri));
        using var partStream = part.GetStream();
        using var reader = new StreamReader(partStream);
        return reader.ReadToEnd();
    }

    private static readonly PartInfo Part1 = new(new("/part1", UriKind.Relative), "type1/content");
    private static readonly PartInfo Part2 = new(new("/part2", UriKind.Relative), "type2/content");

    private static readonly RelationshipInfo Relationship1 = new("mailto:test@", TargetMode.External, "relationship1", "id1");

    private record PartInfo(Uri Uri, string ContentType);

    private record RelationshipInfo(string Target, TargetMode Mode, string Relationship, string Id)
    {
        public Uri TargetUri => new Uri(Target, UriKind.RelativeOrAbsolute);
    }

    private static IFeatureCollection AddPackage(IFeatureCollection features, bool isReadOnly)
    {
        var stream = new MemoryStream();
        return AddPackage(features, stream, isReadOnly);
    }

    private static IFeatureCollection AddPackage(IFeatureCollection features, Stream stream, bool isReadOnly)
    {
        CreateSimplePackage(stream);
        AddProblemRelationships(stream);

        var package = Substitute.ForPartsOf<OpenXmlPackage>();
        package.Features.Returns(features);

        package.WithStorage(stream, isReadOnly ? PackageOpenMode.Read : PackageOpenMode.ReadWrite);

        return features.EnableSavePackage();
    }

    private static void CreateSimplePackage(Stream stream)
    {
        var package = Package.Open(stream, FileMode.CreateNew);

        package.CreatePart(Part1.Uri, Part1.ContentType);
        package.CreatePart(Part2.Uri, Part2.ContentType);

        package.Close();

        stream.Position = 0;
    }

    private static void AddProblemRelationships(Stream stream)
    {
        using var package = Package.Open(stream, FileMode.Open);
        var part = package.CreatePart(PackUriHelper.GetRelationshipPartUri(Part1.Uri), "application/vnd.openxmlformats-package.relationships+xml");

        using (var partStream = part.GetStream(FileMode.Create, FileAccess.Write))
        {
            var bytes = Encoding.UTF8.GetBytes(GetRelationshipContents(Relationship1));
            partStream.Write(bytes, 0, bytes.Length);
        }

        stream.Position = 0;
    }

    private static string GetRelationshipContents(RelationshipInfo relationship) => $"""
            <?xml version="1.0" encoding="utf-8"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Type="{relationship.Relationship}" TargetMode="{relationship.Mode}" Target="{relationship.Target}" Id="{relationship.Id}" />
            </Relationships>
            """;

    private sealed class DisposableFeature : IDisposableFeature, IDisposable
    {
        private Action? _dispose;

        void IDisposable.Dispose() => _dispose?.Invoke();

        void IDisposableFeature.Register(Action disposable)
            => _dispose = disposable + _dispose;
    }
}
