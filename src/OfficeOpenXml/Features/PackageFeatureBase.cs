// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Diagnostics.CodeAnalysis;
using System.IO.Packaging;
using OfficeOpenXml;
using OfficeOpenXml.Features;
using OfficeOpenXml.Packaging;

abstract class PackageFeatureBase : IPackage,
    IPackageFeature,
    IRelationshipFilterFeature,
    IPackageProperties,
    IPackageInitializer
{
    RelationshipCollection? relationships;
    Action<PackageRelationshipBuilder>? relationshipFilter;
    Action<PackageRelationshipBuilder>? relationshipCreated;
    Action<Uri>? relationshipsReading;
    Dictionary<Uri, PackagePart>? parts;

    protected PackageFeatureBase()
    {
    }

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

    void IPackage.Save() => Package.Flush();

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
        set => Package.PackageProperties.Title = value;
    }

    string? IPackageProperties.Subject
    {
        get => Package.PackageProperties.Subject;
        set => Package.PackageProperties.Subject = value;
    }

    string? IPackageProperties.Creator
    {
        get => Package.PackageProperties.Creator;
        set => Package.PackageProperties.Creator = value;
    }

    string? IPackageProperties.Keywords
    {
        get => Package.PackageProperties.Keywords;
        set => Package.PackageProperties.Keywords = value;
    }

    string? IPackageProperties.Description
    {
        get => Package.PackageProperties.Description;
        set => Package.PackageProperties.Description = value;
    }

    string? IPackageProperties.LastModifiedBy
    {
        get => Package.PackageProperties.LastModifiedBy;
        set => Package.PackageProperties.LastModifiedBy = value;
    }

    string? IPackageProperties.Revision
    {
        get => Package.PackageProperties.Revision;
        set => Package.PackageProperties.Revision = value;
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
        set => Package.PackageProperties.Category = value;
    }

    string? IPackageProperties.Identifier
    {
        get => Package.PackageProperties.Identifier;
        set => Package.PackageProperties.Identifier = value;
    }

    string? IPackageProperties.ContentType
    {
        get => Package.PackageProperties.ContentType;
        set => Package.PackageProperties.ContentType = value;
    }

    string? IPackageProperties.Language
    {
        get => Package.PackageProperties.Language;
        set => Package.PackageProperties.Language = value;
    }

    string? IPackageProperties.Version
    {
        get => Package.PackageProperties.Version;
        set => Package.PackageProperties.Version = value;
    }

    string? IPackageProperties.ContentStatus
    {
        get => Package.PackageProperties.ContentStatus;
        set => Package.PackageProperties.ContentStatus = value;
    }

    sealed class PackagePart : IPackagePart
    {
        readonly PartRelationshipCollection relationships;

        public PackagePart(PackageFeatureBase package, System.IO.Packaging.PackagePart part)
        {
            relationships = new(package, part.Uri);

            Part = part;
        }

        public System.IO.Packaging.PackagePart Part { get; set; }

        IPackage IPackagePart.Package => relationships.Feature;

        public Uri Uri => Part.Uri;

        public string ContentType => Part.ContentType;

        public IRelationshipCollection Relationships => relationships;

        public Stream GetStream(FileMode open, FileAccess write)
            => Part.GetStream(open, write);
    }

    sealed class PackageRelationshipCollection : RelationshipCollection
    {
        public PackageRelationshipCollection(PackageFeatureBase feature)
            : base(feature)
        {
        }

        protected override Uri Uri => OpenXmlPackage.Uri;

        protected override PackageRelationship CreateRelationshipInternal(Uri targetUri, TargetMode targetMode, string relationshipType, string? id = null)
            => Feature.Package.CreateRelationship(targetUri, targetMode, relationshipType, id);

        protected override void Delete(string id)
            => Feature.Package.DeleteRelationship(id);

        protected override IEnumerable<PackageRelationship> GetRelationships()
            => Feature.Package.GetRelationships();
    }

    sealed class PartRelationshipCollection : RelationshipCollection
    {
        public PartRelationshipCollection(PackageFeatureBase feature, Uri uri)
            : base(feature) => Uri = uri;

        protected override Uri Uri { get; }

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

    abstract class RelationshipCollection : IRelationshipCollection
    {
        Dictionary<string, PackageRelationshipBuilder>? relationships;

        public RelationshipCollection(PackageFeatureBase feature) => Feature = feature;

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
            Load();

            // After the package was opened again, it reads the relationships again before it changes them
            Feature.RunReading(Uri);

            var relationship = new PackageRelationshipBuilder(Uri, CreateRelationshipInternal(targetUri, targetMode, relationshipType, id));
            Relationships.Add(relationship.Id, relationship);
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

        public PackageFeatureBase Feature { get; }

        public int Count => Relationships.Count;
    }
}
