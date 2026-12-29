// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#if NETFRAMEWORK
using System.IO.IsolatedStorage;
#endif

abstract class PackageFeatureBase : IPackage,
    IPackageFeature,
    IRelationshipFilterFeature,
    IPackageProperties,
    IPackageInitializer
{
    RelationshipCollection? relationships;
    Action<PackageRelationshipBuilder>? relationshipFilter;
    Action<Uri>? relationshipCreating;
    Action<PackageRelationshipBuilder>? relationshipCreated;
    Action<Uri>? relationshipsReading;
    Dictionary<Uri, PackagePart>? parts;

#if NETFRAMEWORK
    // The parts, or "/" for the package, that got relationships since the last save
    readonly HashSet<Uri> addedRelationships = [];
#endif

    protected abstract Package Package { get; }

    PackagePart GetOrCreatePart(System.IO.Packaging.PackagePart part)
    {
        if (parts is not null && parts.TryGetValue(part.Uri, out var existing))
        {
            Debug.Assert(existing.Part == part);
            return existing;
        }

        parts ??= [];

        var newItem = new PackagePart(this, part);
        parts[part.Uri] = newItem;
        return newItem;
    }

    protected void UpdateCachedItems()
    {
        if (parts is null)
        {
            return;
        }

        // A copy, because .NET Framework can't remove items while enumerating
        foreach (var (uri, part) in parts.ToList())
        {
            if (Package.PartExists(uri))
            {
                part.Part = Package.GetPart(uri);
            }
            else
            {
                parts.Remove(uri);
            }
        }
    }

    FileAccess IPackage.FileOpenAccess => Package.FileOpenAccess;

    public PackageProperties PackageProperties => Package.PackageProperties;

    IEnumerable<IPackagePart> IPackage.GetParts()
    {
        foreach (var part in Package.GetParts())
        {
            yield return GetOrCreatePart(part);
        }
    }

    IPackagePart IPackage.GetPart(Uri uriTarget) => GetOrCreatePart(Package.GetPart(uriTarget));

    bool IPackage.PartExists(Uri partUri) => Package.PartExists(partUri);

    void IPackage.Save()
    {
        Package.Flush();

#if NETFRAMEWORK
        FinishSaving();
#endif
    }

#if NETFRAMEWORK
    // After Flush, the package of .NET Framework can still have the end of the compressed data of a part in memory,
    // and only write it when it is closed. The archive has the length of that part already, so reading it fails.
    // This makes it write the rest, without closing it:
    // - The stream that it writes relationships to stays open, and the end is only there once a stream is closed.
    //   Reading the relationships adds it.
    // - A part whose stream was flushed and then closed, as an XmlWriter does, is complete in memory. The package
    //   doesn't notice that this still has to be written, and the same goes for [Content_Types].xml. It does after
    //   writing to any part, even if that is nothing. The relationships of the package aren't written again.
    void FinishSaving()
    {
        // The parts of any other package can't be read
        if (Package.FileOpenAccess != FileAccess.ReadWrite)
        {
            return;
        }

        foreach (var uri in addedRelationships)
        {
            if (MayNeedIsolatedStorage(uri) && !hasIsolatedStorage.Value)
            {
                continue;
            }

            using var stream = OpenRelationships(uri, FileAccess.Read);
            stream?.ReadByte();
        }

        addedRelationships.Clear();

        using var packageRelationships = OpenRelationships(OpenXmlPackage.Uri, FileAccess.Write);
        packageRelationships?.Write([], 0, 0);
    }

    // Reading more than about 9 MB of relationships moves them to isolated storage. An AppDomain that doesn't have it
    // would throw, and the document couldn't be closed either (docs/IsolatedStorage.md). Those relationships can only be
    // read after closing the document, which doesn't need the storage. An address can be long, so this starts early.
    bool MayNeedIsolatedStorage(Uri source) =>
        parts is not null &&
        parts.TryGetValue(source, out var part) &&
        part.Relationships.Count > 1000;

    static readonly Lazy<bool> hasIsolatedStorage = new(() =>
    {
        try
        {
            using var store = IsolatedStorageFile.GetUserStoreForDomain();
            return true;
        }
        catch (IsolatedStorageException)
        {
            return false;
        }
    });

    // Null when there are no relationships, because then there is no part for them either
    Stream? OpenRelationships(Uri source, FileAccess access)
    {
        var uri = PackUriHelper.GetRelationshipPartUri(source);
        return Package.PartExists(uri) ? Package.GetPart(uri).GetStream(FileMode.Open, access) : null;
    }
#endif

    public IPackagePart CreatePart(Uri partUri, string contentType, CompressionOption compressionOption) => GetOrCreatePart(Package.CreatePart(partUri, contentType, compressionOption));

    public void DeletePart(Uri uri)
    {
        parts?.Remove(uri);
        Package.DeletePart(uri);
    }

    IPackage IPackageFeature.Package => this;

    public virtual PackageCapabilities Capabilities
    {
        get
        {
            // ZipArchive.Flush only exists on .NET Framework (https://github.com/dotnet/runtime/issues/24149)
#if NETFRAMEWORK
            var canSave = Package.FileOpenAccess.HasFlag(FileAccess.Write) ? PackageCapabilities.Save : PackageCapabilities.None;
            var uriSupport = GetSupportsMalformedUri() ? PackageCapabilities.MalformedUri : PackageCapabilities.None;

            return canSave | uriSupport | PackageCapabilities.Cached | PackageCapabilities.LargePartStreams;
#else
            return PackageCapabilities.Cached;
#endif
        }
    }

    IRelationshipCollection IPackage.Relationships => relationships ??= new PackageRelationshipCollection(this);

#if NETFRAMEWORK
    static bool GetSupportsMalformedUri()
        => Uri.TryCreate("mailto:one@", UriKind.RelativeOrAbsolute, out _);
#endif

    public virtual void Reload(FileMode? mode = null, FileAccess? access = null)
        => throw new NotSupportedException();

    internal void RunFilter(PackageRelationshipBuilder relationship) => relationshipFilter?.Invoke(relationship);

    void IRelationshipFilterFeature.AddFilter(Action<PackageRelationshipBuilder> action)
        => relationshipFilter += action;

    internal void RunCreating(Uri targetUri) => relationshipCreating?.Invoke(targetUri);

    void IRelationshipFilterFeature.AddCreating(Action<Uri> action)
        => relationshipCreating += action;

    internal void RunCreated(PackageRelationshipBuilder relationship) => relationshipCreated?.Invoke(relationship);

    void IRelationshipFilterFeature.AddCreated(Action<PackageRelationshipBuilder> action)
        => relationshipCreated += action;

    internal void RunReading(Uri partUri) => relationshipsReading?.Invoke(partUri);

    void IRelationshipFilterFeature.AddReading(Action<Uri> action)
        => relationshipsReading += action;

    // On .NET this doesn't write to the file or stream, because the archive is only written when it is closed
    void IRelationshipFilterFeature.WriteChangedRelationships() => Package.Flush();

    protected virtual void Register(IFeatureCollection features)
    {
        features.Set<IPackageFeature>(this);
        features.Set<IRelationshipFilterFeature>(this);
    }

    void IPackageInitializer.Initialize(OpenXmlPackage package) => Register(package.Features);

    IPackageProperties IPackage.PackageProperties => this;

    string? IPackageProperties.Title
    {
        get => Package.PackageProperties.Title;
        set => Package.PackageProperties.Title = XmlText.Remove(value);
    }

    string? IPackageProperties.Subject
    {
        get => Package.PackageProperties.Subject;
        set => Package.PackageProperties.Subject = XmlText.Remove(value);
    }

    string? IPackageProperties.Creator
    {
        get => Package.PackageProperties.Creator;
        set => Package.PackageProperties.Creator = XmlText.Remove(value);
    }

    string? IPackageProperties.Keywords
    {
        get => Package.PackageProperties.Keywords;
        set => Package.PackageProperties.Keywords = XmlText.Remove(value);
    }

    string? IPackageProperties.Description
    {
        get => Package.PackageProperties.Description;
        set => Package.PackageProperties.Description = XmlText.Remove(value);
    }

    string? IPackageProperties.LastModifiedBy
    {
        get => Package.PackageProperties.LastModifiedBy;
        set => Package.PackageProperties.LastModifiedBy = XmlText.Remove(value);
    }

    string? IPackageProperties.Revision
    {
        get => Package.PackageProperties.Revision;
        set => Package.PackageProperties.Revision = XmlText.Remove(value);
    }

    DateTime? IPackageProperties.LastPrinted
    {
        get => Package.PackageProperties.LastPrinted;
        set => Package.PackageProperties.LastPrinted = value;
    }

    DateTime? IPackageProperties.Created
    {
        get => Package.PackageProperties.Created;
        set => Package.PackageProperties.Created = value;
    }

    DateTime? IPackageProperties.Modified
    {
        get => Package.PackageProperties.Modified;
        set => Package.PackageProperties.Modified = value;
    }

    string? IPackageProperties.Category
    {
        get => Package.PackageProperties.Category;
        set => Package.PackageProperties.Category = XmlText.Remove(value);
    }

    string? IPackageProperties.Identifier
    {
        get => Package.PackageProperties.Identifier;
        set => Package.PackageProperties.Identifier = XmlText.Remove(value);
    }

    string? IPackageProperties.ContentType
    {
        get => Package.PackageProperties.ContentType;
        set => Package.PackageProperties.ContentType = XmlText.Remove(value);
    }

    string? IPackageProperties.Language
    {
        get => Package.PackageProperties.Language;
        set => Package.PackageProperties.Language = XmlText.Remove(value);
    }

    string? IPackageProperties.Version
    {
        get => Package.PackageProperties.Version;
        set => Package.PackageProperties.Version = XmlText.Remove(value);
    }

    string? IPackageProperties.ContentStatus
    {
        get => Package.PackageProperties.ContentStatus;
        set => Package.PackageProperties.ContentStatus = XmlText.Remove(value);
    }

    sealed class PackagePart(PackageFeatureBase package, System.IO.Packaging.PackagePart part) : IPackagePart
    {
        readonly PartRelationshipCollection relationships = new(package, part.Uri);

        public System.IO.Packaging.PackagePart Part { get; set; } = part;

        IPackage IPackagePart.Package => relationships.Feature;

        public Uri Uri => Part.Uri;

        public string ContentType => Part.ContentType;

        public IRelationshipCollection Relationships => relationships;

        public Stream GetStream(FileMode open, FileAccess write)
            => Part.GetStream(open, write);
    }

    sealed class PackageRelationshipCollection(PackageFeatureBase feature) : RelationshipCollection(feature)
    {
        protected override Uri Uri => OpenXmlPackage.Uri;

        protected override PackageRelationship CreateRelationshipInternal(Uri targetUri, TargetMode targetMode, string relationshipType, string? id = null)
            => Feature.Package.CreateRelationship(targetUri, targetMode, relationshipType, id);

        protected override void Delete(string id)
            => Feature.Package.DeleteRelationship(id);

        protected override IEnumerable<PackageRelationship> GetRelationships()
            => Feature.Package.GetRelationships();
    }

    sealed class PartRelationshipCollection(PackageFeatureBase feature, Uri uri) : RelationshipCollection(feature)
    {
        protected override Uri Uri { get; } = uri;

        protected override PackageRelationship CreateRelationshipInternal(Uri targetUri, TargetMode targetMode, string relationshipType, string? id = null)
            => Feature.Package.GetPart(Uri).CreateRelationship(targetUri, targetMode, relationshipType, id);

        protected override void Delete(string id)
            => Feature.Package.GetPart(Uri).DeleteRelationship(id);

        protected override IEnumerable<PackageRelationship> GetRelationships()
        {
            try
            {
                return Feature.Package.GetPart(Uri).GetRelationships();
            }
            catch (UriFormatException ex)
            {
                throw new OpenXmlPackageException(ExceptionMessages.MalformedUri, ex);
            }
        }
    }

    abstract class RelationshipCollection(PackageFeatureBase feature) : IRelationshipCollection
    {
        Dictionary<string, PackageRelationshipBuilder>? relationships;

        Dictionary<string, PackageRelationshipBuilder> Relationships
        {
            get
            {
                Load();

                return relationships;
            }
        }

        [MemberNotNull(nameof(relationships))]
        void Load()
        {
            if (relationships is null)
            {
                relationships = [];
                Feature.RunReading(Uri);

                foreach (var relationship in GetRelationships())
                {
                    var wrapped = new PackageRelationshipBuilder(Uri, relationship);
                    Feature.RunFilter(wrapped);

                    if (!wrapped.IsRemoved)
                    {
                        relationships.Add(wrapped.Id, wrapped);
                    }
                }
            }
        }

        protected abstract Uri Uri { get; }

        protected abstract IEnumerable<PackageRelationship> GetRelationships();

        protected abstract void Delete(string id);

        protected abstract PackageRelationship CreateRelationshipInternal(Uri targetUri, TargetMode targetMode, string relationshipType, string? id = null);

        public IPackageRelationship Create(Uri targetUri, TargetMode targetMode, string relationshipType, string? id = null)
        {
            Feature.RunCreating(targetUri);
            Load();

            // After the package was opened again, it reads the relationships again before it changes them
            Feature.RunReading(Uri);

            var relationship = new PackageRelationshipBuilder(Uri, CreateRelationshipInternal(XmlText.GetTarget(targetUri), targetMode, relationshipType, id));
            Relationships.Add(relationship.Id, relationship);
#if NETFRAMEWORK
            Feature.addedRelationships.Add(Uri);
#endif
            Feature.RunCreated(relationship);
            return relationship;
        }

        public void Remove(string id)
        {
            Relationships.Remove(id);
            Feature.RunReading(Uri);
            Delete(id);
        }

        public IPackageRelationship this[string id]
            => Relationships.TryGetValue(id, out var existing) ? existing : throw new InvalidOperationException();

        public bool Contains(string id)
            => Relationships.ContainsKey(id);

        public IEnumerator<IPackageRelationship> GetEnumerator()
        {
            foreach (var item in Relationships.Values)
            {
                yield return item;
            }
        }

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        public PackageFeatureBase Feature { get; } = feature;

        public int Count => Relationships.Count;
    }
}
