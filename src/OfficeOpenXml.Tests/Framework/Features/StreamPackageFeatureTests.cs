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
        await Assert.That(relationships[0].RelationshipType).IsEqualTo(Relationship1.Relationship);
        await Assert.That(relationships[0].TargetMode).IsEqualTo(Relationship1.Mode);
        await Assert.That(relationships[0].TargetUri).IsEqualTo(Relationship1.TargetUri);
        await Assert.That(relationships[0].Id).IsEqualTo(Relationship1.Id);
        await Assert.That(relationships[1].RelationshipType).IsEqualTo(Relationship2.Relationship);
        await Assert.That(relationships[1].TargetMode).IsEqualTo(Relationship2.Mode);
        await Assert.That(relationships[1].TargetUri).IsEqualTo(Relationship2.TargetUri);
        await Assert.That(relationships[1].Id).IsEqualTo(Relationship2.Id);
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
        var relationship1 = package.Relationships[Relationship1.Id];
        var relationship2 = package.Relationships[Relationship1.Id];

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
        await Assert.That(package.Relationships[Relationship1.Id]).IsNotNull(); // This will cache the relationship
        package.Relationships.Remove(Relationship1.Id);
        Assert.ThrowsExactly<InvalidOperationException>(() => _ = package.Relationships[Relationship1.Id]);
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
        await Assert.That(items[0].Uri).IsEqualTo(Part1.Uri);
        await Assert.That(items[0].ContentType).IsEqualTo(Part1.ContentType);
        await Assert.That(items[1].Uri).IsEqualTo(Part2.Uri);
        await Assert.That(items[1].ContentType).IsEqualTo(Part2.ContentType);
        await Assert.That(items[2].Uri).IsEqualTo(PartRels.Uri);
        await Assert.That(items[2].ContentType).IsEqualTo(PartRels.ContentType);
        await Assert.That(items[3].Uri).IsEqualTo(Part1Rels.Uri);
        await Assert.That(items[3].ContentType).IsEqualTo(Part1Rels.ContentType);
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
        var result = package.GetPart(Part1.Uri);

        // Assert
        await Assert.That(result.Uri).IsEqualTo(Part1.Uri);
        await Assert.That(result.ContentType).IsEqualTo(Part1.ContentType);
    }

    [Test]
    public async Task GetPartCached()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var feature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var package = (IPackage)feature;

        // Act
        var result1 = package.GetPart(Part1.Uri);
        var result2 = package.GetPart(Part1.Uri);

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
        var part1Before = feature.Package.GetPart(Part1.Uri);
        feature.Reload();
        var part1After = feature.Package.GetPart(Part1.Uri);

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
        await Assert.That(feature.Package.PartExists(Part1.Uri)).IsFalse();
    }

    [Test]
    public async Task PackagePartReloadingWhenPacakgeIsCreated()
    {
        // Arrange
        using var stream = new MemoryStream();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.Create);
        var feature = (IPackageFeature)streamFeature;

        // Act
        var part1Before = feature.Package.CreatePart(Part1.Uri, Part1.ContentType, CompressionOption.Normal);
        feature.Reload();
        var part1After = feature.Package.GetPart(Part1.Uri);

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

        await Assert.That(relationshipsAfter[0].Id).IsEqualTo(Relationship1.Id);
        await Assert.That(relationshipsAfter[0].TargetMode).IsEqualTo(Relationship1.Mode);
        await Assert.That(relationshipsAfter[0].RelationshipType).IsEqualTo(Relationship1.Relationship);
        await Assert.That(relationshipsAfter[0].TargetUri).IsEqualTo(Relationship1.TargetUri);
    }

    [Test]
    public async Task PartRelationship()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var feature = (IPackageFeature)streamFeature;
        var part = feature.Package.GetPart(Part1.Uri);

        // Act
        var relationship = part.Relationships[Part1Relationship1.Id];

        // Assert
        await Assert.That(relationship.Id).IsEqualTo(Part1Relationship1.Id);
        await Assert.That(relationship.RelationshipType).IsEqualTo(Part1Relationship1.Relationship);
        await Assert.That(relationship.TargetMode).IsEqualTo(Part1Relationship1.Mode);
        await Assert.That(relationship.TargetUri).IsEqualTo(Part1Relationship1.TargetUri);
    }

    [Test]
    public async Task PartRelationshipRemoved()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.ReadWrite);
        var feature = (IPackageFeature)streamFeature;
        var part = feature.Package.GetPart(Part1.Uri);

        // Act/Assert
        await Assert.That(part.Relationships[Part1Relationship1.Id]).IsNotNull(); // This will cache the relationship
        part.Relationships.Remove(Part1Relationship1.Id);
        Assert.ThrowsExactly<InvalidOperationException>(() => _ = part.Relationships[Part1Relationship1.Id]);
    }

    [Test]
    public async Task PartGetRelationships()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var feature = (IPackageFeature)streamFeature;
        var part = feature.Package.GetPart(Part1.Uri);

        // Act
        var relationships = part.Relationships;

        // Assert
        var items = relationships.ToList();
        await Assert.That(items).Count().IsEqualTo(1);
        await Assert.That(items[0].Id).IsEqualTo(Part1Relationship1.Id);
        await Assert.That(items[0].RelationshipType).IsEqualTo(Part1Relationship1.Relationship);
        await Assert.That(items[0].TargetMode).IsEqualTo(Part1Relationship1.Mode);
        await Assert.That(items[0].TargetUri).IsEqualTo(Part1Relationship1.TargetUri);
    }

    [Test]
    public async Task PartGetRelationshipsCached()
    {
        // Arrange
        using var stream = CreateSimplePackage();
        using var streamFeature = new StreamPackageFeature(stream, PackageOpenMode.Read);
        var feature = (IPackageFeature)streamFeature;
        var part = feature.Package.GetPart(Part1.Uri);

        // Act
        var relationshipFromEnumerable = part.Relationships.Single();
        var relationship = part.Relationships[Part1Relationship1.Id];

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
        var part = feature.Package.GetPart(Part1.Uri);

        // Act
        var relationshipBefore = part.Relationships[Part1Relationship1.Id];
        feature.Reload();
        var relationshipAfter = part.Relationships[Part1Relationship1.Id];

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

    static readonly PartInfo Part1 = new(new("/part1", UriKind.Relative), "type1/content");
    static readonly PartInfo Part2 = new(new("/part2", UriKind.Relative), "type2/content");
    static readonly PartInfo PartRels = new(new("/_rels/.rels", UriKind.Relative), "application/vnd.openxmlformats-package.relationships+xml");
    static readonly PartInfo Part1Rels = new(new("/_rels/part1.rels", UriKind.Relative), "application/vnd.openxmlformats-package.relationships+xml");

    static readonly RelationshipInfo Relationship1 = new(new("/relationship1", UriKind.Relative), TargetMode.Internal, "relationship1", "id1");
    static readonly RelationshipInfo Relationship2 = new(new("/relationship2", UriKind.Relative), TargetMode.Internal, "relationship2", "id2");
    static readonly RelationshipInfo Part1Relationship1 = new(new("/part1Relationship1", UriKind.Relative), TargetMode.Internal, "p1relationship2", "p1id2");

    record PartInfo(Uri Uri, string ContentType);

    record RelationshipInfo(Uri TargetUri, TargetMode Mode, string Relationship, string Id);

    static Stream CreateSimplePackage()
    {
        var stream = new MemoryStream();
        var package = Package.Open(stream, FileMode.CreateNew);

        var part1 = package.CreatePart(Part1.Uri, Part1.ContentType);
        part1.CreateRelationship(Part1Relationship1.TargetUri, Part1Relationship1.Mode, Part1Relationship1.Relationship, Part1Relationship1.Id);

        package.CreatePart(Part2.Uri, Part2.ContentType);

        package.CreateRelationship(Relationship1.TargetUri, Relationship1.Mode, Relationship1.Relationship, Relationship1.Id);
        package.CreateRelationship(Relationship2.TargetUri, Relationship2.Mode, Relationship2.Relationship, Relationship2.Id);

        package.Close();

        stream.Position = 0;

        return stream;
    }
}
