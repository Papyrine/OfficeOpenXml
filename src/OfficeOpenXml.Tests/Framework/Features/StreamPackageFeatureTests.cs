// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System.IO.Packaging;
using NSubstitute;
using OfficeOpenXml.Packaging;
using static OfficeOpenXml.Tests.TestAssets;

namespace OfficeOpenXml.Features.Tests;

public class StreamPackageFeatureTests
{
    [Test]
    public void NoNull() => Assert.ThrowsExactly<ArgumentNullException>(() => new StreamPackageFeature(null!, PackageOpenMode.Read));

    [Test]
    public void StreamMustBeReadable()
    {
        // Arrange
        var stream = Substitute.ForPartsOf<Stream>();
        stream.CanRead.Returns(false);

        // Act
        Assert.ThrowsExactly<OpenXmlPackageException>(() => new StreamPackageFeature(stream, PackageOpenMode.ReadWrite));
    }

    [Arguments((int)PackageOpenMode.Create)]
    [Arguments((int)PackageOpenMode.ReadWrite)]
    [Test]
    public void StreamMustBeWriteable(int intMode)
    {
        // Arrange
        var mode = (PackageOpenMode)intMode;
        var stream = Substitute.ForPartsOf<Stream>();
        stream.CanRead.Returns(true);
        stream.CanWrite.Returns(false);

        Assert.ThrowsExactly<OpenXmlPackageException>(() => new StreamPackageFeature(stream, mode));
    }

    [Arguments((int)PackageOpenMode.Create, FileAccess.ReadWrite, true)]
    [Arguments((int)PackageOpenMode.Read, FileAccess.Read, false)]
    [Arguments((int)PackageOpenMode.ReadWrite, FileAccess.ReadWrite, true)]
    [Test]
    public async Task ValidateCapabilities(int intMode, FileAccess access, bool canSave)
    {
        // Arrange
        var mode = (PackageOpenMode)intMode;
        using var stream = CreateSimplePackage();
        using var package = new StreamPackageFeature(stream, mode);

        var asFeature = (IPackageFeature)package;
        var asPackage = asFeature.Package;

        var canSaveExpected
#if NETFRAMEWORK
            = canSave;
#else
            = false;
#endif

        var largeParts
#if NETFRAMEWORK
            = true;
#else
            = false;
#endif

        // Act/Assert
        await Assert.That(package.Stream.CanWrite).IsEqualTo(canSave);
        await Assert.That(asPackage.FileOpenAccess).IsEqualTo(access);
        await Assert.That(asFeature.Capabilities.HasFlag(PackageCapabilities.Save)).IsEqualTo(canSaveExpected);
        await Assert.That(asFeature.Capabilities.HasFlag(PackageCapabilities.Cached)).IsTrue();
        await Assert.That(asFeature.Capabilities.HasFlag(PackageCapabilities.Reload)).IsTrue();
        await Assert.That(asFeature.Capabilities.HasFlag(PackageCapabilities.LargePartStreams)).IsEqualTo(largeParts);
    }

    [Test]
    public async Task GetRelationships()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var feature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var package = (IPackage)feature;

        // Act
        var relationships = package.Relationships.ToList();

        await Assert.That(relationships).Count().IsEqualTo(2);
        await Assert.That(relationships[0].RelationshipType).IsEqualTo(relationship1.Relationship);
        await Assert.That(relationships[0].TargetMode).IsEqualTo(relationship1.Mode);
        await Assert.That(relationships[0].TargetUri).IsEqualTo(relationship1.TargetUri);
        await Assert.That(relationships[0].Id).IsEqualTo(relationship1.Id);
        await Assert.That(relationships[1].RelationshipType).IsEqualTo(relationship2.Relationship);
        await Assert.That(relationships[1].TargetMode).IsEqualTo(relationship2.Mode);
        await Assert.That(relationships[1].TargetUri).IsEqualTo(relationship2.TargetUri);
        await Assert.That(relationships[1].Id).IsEqualTo(relationship2.Id);
    }

    [Test]
    public async Task RelationshipsCached()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var feature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var package = (IPackage)feature;

        // Act
        var relationships1 = package.Relationships.ToList();
        var relationships2 = package.Relationships.ToList();

        // Assert
        await Assert.That(relationships1.Count).IsEqualTo(2);
        await Assert.That(relationships2.Count).IsEqualTo(2);
        await Assert.That(relationships2[0]).IsSameReferenceAs(relationships1[0]);
        await Assert.That(relationships2[1]).IsSameReferenceAs(relationships1[1]);
    }

    [Test]
    public async Task RelationshipCached()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var feature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var package = (IPackage)feature;

        // Act
        var relationship1 = package.Relationships[StreamPackageFeatureTests.relationship1.Id];
        var relationship2 = package.Relationships[StreamPackageFeatureTests.relationship1.Id];

        // Assert
        await Assert.That(relationship2).IsSameReferenceAs(relationship1);
    }

    [Test]
    public async Task RelationshipRemoved()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var feature = new StreamPackageFeature(stream, PackageOpenMode.ReadWrite);
        var package = (IPackage)feature;

        // Act/Assert
        await Assert.That(package.Relationships[relationship1.Id]).IsNotNull(); // This will cache the relationship
        package.Relationships.Remove(relationship1.Id);
        Assert.ThrowsExactly<InvalidOperationException>(() => _ = package.Relationships[relationship1.Id]);
    }

    [Test]
    public async Task GetParts()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var feature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var package = (IPackage)feature;

        // Act
        var result = package.GetParts();

        // Assert
        var items = result.ToList();
        await Assert.That(items).Count().IsEqualTo(4);
        await Assert.That(items[0].Uri).IsEqualTo(part1.Uri);
        await Assert.That(items[0].ContentType).IsEqualTo(part1.ContentType);
        await Assert.That(items[1].Uri).IsEqualTo(part2.Uri);
        await Assert.That(items[1].ContentType).IsEqualTo(part2.ContentType);
        await Assert.That(items[2].Uri).IsEqualTo(partRels.Uri);
        await Assert.That(items[2].ContentType).IsEqualTo(partRels.ContentType);
        await Assert.That(items[3].Uri).IsEqualTo(part1Rels.Uri);
        await Assert.That(items[3].ContentType).IsEqualTo(part1Rels.ContentType);
    }

    [Test]
    public async Task GetPartsCached()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var feature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var package = (IPackage)feature;

        // Act
        var parts1 = package.GetParts().ToList();
        var parts2 = package.GetParts().ToList();

        // Act
        await Assert.That(parts2[0]).IsSameReferenceAs(parts1[0]);
        await Assert.That(parts2[1]).IsSameReferenceAs(parts1[1]);
    }

    [Test]
    public async Task GetPart()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var feature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var package = (IPackage)feature;

        // Act
        var result = package.GetPart(part1.Uri);

        // Assert
        await Assert.That(result.Uri).IsEqualTo(part1.Uri);
        await Assert.That(result.ContentType).IsEqualTo(part1.ContentType);
    }

    [Test]
    public async Task GetPartCached()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var feature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var package = (IPackage)feature;

        // Act
        var result1 = package.GetPart(part1.Uri);
        var result2 = package.GetPart(part1.Uri);

        // Assert
        await Assert.That(result2).IsSameReferenceAs(result1);
    }

    [Test]
    public async Task PackagePartAfterReload()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var feature = (IPackageFeature)streamFeature;

        // Act
        var part1Before = feature.Package.GetPart(part1.Uri);
        feature.Reload();
        var part1After = feature.Package.GetPart(part1.Uri);

        // Assert
        await Assert.That(part1After).IsSameReferenceAs(part1Before);
        await Assert.That(part1Before.Uri).IsEqualTo(part1After.Uri);
        await Assert.That(part1Before.ContentType).IsEqualTo(part1After.ContentType);
    }

    [Test]
    public async Task PartsMissingFromNewStreamAreRemoved()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var feature = (IPackageFeature)streamFeature;
        await Assert.That(feature.Package.GetParts().Count()).IsGreaterThan(1);

        var emptyStream = new MemoryStream();
        Package.Open(emptyStream, FileMode.CreateNew).Close();

        // Act
        streamFeature.Stream = emptyStream;

        // Assert
        await Assert.That(feature.Package.GetParts()).IsEmpty();
        await Assert.That(feature.Package.PartExists(part1.Uri)).IsFalse();
    }

    [Test]
    public async Task PackagePartReloadingWhenPacakgeIsCreated()
    {
        // Arrange
        using var stream = new MemoryStream();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.Create);
        var feature = (IPackageFeature)streamFeature;

        // Act
        var part1Before = feature.Package.CreatePart(part1.Uri, part1.ContentType, CompressionOption.Normal);
        feature.Reload();
        var part1After = feature.Package.GetPart(part1.Uri);

        // Assert
        await Assert.That(part1After).IsSameReferenceAs(part1Before);
        await Assert.That(part1Before.Uri).IsEqualTo(part1After.Uri);
        await Assert.That(part1Before.ContentType).IsEqualTo(part1After.ContentType);
    }

    [Test]
    public async Task PackageRelationshipAfterReload()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var feature = (IPackageFeature)streamFeature;

        // Act
        var relationshipsBefore = feature.Package.Relationships.ToList();
        feature.Reload();
        var relationshipsAfter = feature.Package.Relationships.ToList();

        // Assert
        await Assert.That(relationshipsAfter[0]).IsSameReferenceAs(relationshipsBefore[0]);
        await Assert.That(relationshipsAfter[1]).IsSameReferenceAs(relationshipsBefore[1]);

        await Assert.That(relationshipsAfter[0].Id).IsEqualTo(relationship1.Id);
        await Assert.That(relationshipsAfter[0].TargetMode).IsEqualTo(relationship1.Mode);
        await Assert.That(relationshipsAfter[0].RelationshipType).IsEqualTo(relationship1.Relationship);
        await Assert.That(relationshipsAfter[0].TargetUri).IsEqualTo(relationship1.TargetUri);
    }

    [Test]
    public async Task PartRelationship()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var feature = (IPackageFeature)streamFeature;
        var part = feature.Package.GetPart(part1.Uri);

        // Act
        var relationship = part.Relationships[part1Relationship1.Id];

        // Assert
        await Assert.That(relationship.Id).IsEqualTo(part1Relationship1.Id);
        await Assert.That(relationship.RelationshipType).IsEqualTo(part1Relationship1.Relationship);
        await Assert.That(relationship.TargetMode).IsEqualTo(part1Relationship1.Mode);
        await Assert.That(relationship.TargetUri).IsEqualTo(part1Relationship1.TargetUri);
    }

    [Test]
    public async Task PartRelationshipRemoved()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.ReadWrite);
        var feature = (IPackageFeature)streamFeature;
        var part = feature.Package.GetPart(part1.Uri);

        // Act/Assert
        await Assert.That(part.Relationships[part1Relationship1.Id]).IsNotNull(); // This will cache the relationship
        part.Relationships.Remove(part1Relationship1.Id);
        Assert.ThrowsExactly<InvalidOperationException>(() => _ = part.Relationships[part1Relationship1.Id]);
    }

    [Test]
    public async Task PartGetRelationships()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var feature = (IPackageFeature)streamFeature;
        var part = feature.Package.GetPart(part1.Uri);

        // Act
        var relationships = part.Relationships;

        // Assert
        var items = relationships.ToList();
        await Assert.That(items).Count().IsEqualTo(1);
        await Assert.That(items[0].Id).IsEqualTo(part1Relationship1.Id);
        await Assert.That(items[0].RelationshipType).IsEqualTo(part1Relationship1.Relationship);
        await Assert.That(items[0].TargetMode).IsEqualTo(part1Relationship1.Mode);
        await Assert.That(items[0].TargetUri).IsEqualTo(part1Relationship1.TargetUri);
    }

    [Test]
    public async Task PartGetRelationshipsCached()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var feature = (IPackageFeature)streamFeature;
        var part = feature.Package.GetPart(part1.Uri);

        // Act
        var relationshipFromEnumerable = part.Relationships.Single();
        var relationship = part.Relationships[part1Relationship1.Id];

        // Assert
        await Assert.That(relationshipFromEnumerable).IsSameReferenceAs(relationship);
    }

    [Test]
    public async Task PartReload()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var feature = (IPackageFeature)streamFeature;
        var part = feature.Package.GetPart(part1.Uri);

        // Act
        var relationshipBefore = part.Relationships[part1Relationship1.Id];
        feature.Reload();
        var relationshipAfter = part.Relationships[part1Relationship1.Id];

        // Assert
        await Assert.That(relationshipAfter).IsSameReferenceAs(relationshipBefore);
    }

    [Test]
    [Arguments(true)]
    [Arguments(false)]
    public async Task OpenInvalidStreamFailsGracefully(bool isOwned)
    {
        // Arrange
        var stream = new DisposingWatcherInvalidStream([1, 2, 3, 4]);

        // Act
        Assert.ThrowsExactly<FileFormatException>(() => new StreamPackageFeature(stream, PackageOpenMode.Read, isOwned: isOwned));

        // Assert
        await Assert.That(stream.IsDisposed).IsEqualTo(isOwned);
    }

    sealed class DisposingWatcherInvalidStream : DelegatingStream
    {
        public DisposingWatcherInvalidStream(byte[] bytes)
            : base(new MemoryStream(bytes))
        {
        }

        public bool IsDisposed { get; private set; }

        protected override void Dispose(bool disposing)
        {
            IsDisposed = true;
            base.Dispose(disposing);
        }
    }

    [Test]
    public async Task ThrowsForEncryptedOfficeFile()
    {
        using (var stream = GetStream(TestFiles.Encrypted_pptx, false))
        {
            // Act & Assert
            var ex = Assert.ThrowsExactly<OpenXmlPackageException>(() => new StreamPackageFeature(stream, PackageOpenMode.Read, isOwned: true));
            await Assert.That(ex.Message).IsEqualTo(ExceptionMessages.EncryptedPackageNotSupported);
        }
    }

    static readonly PartInfo part1 = new(new("/part1", UriKind.Relative), "type1/content");
    static readonly PartInfo part2 = new(new("/part2", UriKind.Relative), "type2/content");
    static readonly PartInfo partRels = new(new("/_rels/.rels", UriKind.Relative), "application/vnd.openxmlformats-package.relationships+xml");
    static readonly PartInfo part1Rels = new(new("/_rels/part1.rels", UriKind.Relative), "application/vnd.openxmlformats-package.relationships+xml");

    static readonly RelationshipInfo relationship1 = new(new("/relationship1", UriKind.Relative), TargetMode.Internal, "relationship1", "id1");
    static readonly RelationshipInfo relationship2 = new(new("/relationship2", UriKind.Relative), TargetMode.Internal, "relationship2", "id2");
    static readonly RelationshipInfo part1Relationship1 = new(new("/part1Relationship1", UriKind.Relative), TargetMode.Internal, "p1relationship2", "p1id2");

    record PartInfo(Uri Uri, string ContentType);

    record RelationshipInfo(Uri TargetUri, TargetMode Mode, string Relationship, string Id);

    static Stream CreateSimplePackage()
    {
        var stream = new MemoryStream();
        var package = Package.Open(stream, FileMode.CreateNew);

        var part1 = package.CreatePart(StreamPackageFeatureTests.part1.Uri, StreamPackageFeatureTests.part1.ContentType);
        part1.CreateRelationship(part1Relationship1.TargetUri, part1Relationship1.Mode, part1Relationship1.Relationship, part1Relationship1.Id);

        package.CreatePart(part2.Uri, part2.ContentType);

        package.CreateRelationship(relationship1.TargetUri, relationship1.Mode, relationship1.Relationship, relationship1.Id);
        package.CreateRelationship(relationship2.TargetUri, relationship2.Mode, relationship2.Relationship, relationship2.Id);

        package.Close();

        stream.Position = 0;

        return stream;
    }
}
