// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml.Linq;

static class PackageUriHandlingExtensions
{
    const string relationshipsTagName = "Relationships";
    const string relationshipTagName = "Relationship";
    const string relationshipNamespaceUri = "http://schemas.openxmlformats.org/package/2006/relationships";
    const string targetAttributeName = "Target";
    const string targetModeAttributeName = "TargetMode";
    const string idAttributeName = "Id";

    public static void EnableUriHandling(this OpenXmlPackage package)
        => package.Features.EnableUriHandling();

    [SuppressMessage("Reliability", "CA2000:Dispose objects before losing scope", Justification = "Disposable is registered with package")]
    internal static IFeatureCollection EnableUriHandling(this IFeatureCollection features)
    {
        var packageFeature = features.GetRequired<IPackageFeature>();

        if (packageFeature.Capabilities.HasFlag(PackageCapabilities.MalformedUri))
        {
            return features;
        }

        // A target can't be replaced in a package that is only read. That is done in a copy of what the package
        // was opened on, which is only made once a part has such a target, because nearly no package has one.
        // Where there couldn't be a copy, such a target stays an error.
        var copyBeforeWriting = packageFeature.Package.FileOpenAccess == FileAccess.Read;

        if (copyBeforeWriting && !features.CanEnableWriteableStream())
        {
            return features;
        }

        var relationships = features.GetRequired<IRelationshipFilterFeature>();
        var newFeature = new MalformedUriHandlingPackage(packageFeature, features, relationships, copyBeforeWriting);

        relationships.AddFilter(newFeature.Filter);
        relationships.AddCreated(newFeature.Created);
        relationships.AddReading(newFeature.Reading);
        features.Set<IPackageFeature>(newFeature);
        features.GetRequired<IDisposableFeature>().Register(newFeature);

        return features;
    }

    // For a package that doesn't replace such targets. It doesn't put them back either, so one that another package
    // replaced would be written with the address that was made up for it, and be lost.
    public static void RejectReplacedTargets(this OpenXmlPackage package) =>
        package.Features
            .GetRequired<IRelationshipFilterFeature>()
            .AddCreating(_ =>
            {
                if (_ is RewrittenUri uri)
                {
                    throw new OpenXmlPackageException(SR.Format(ExceptionMessages.MalformedUriNotSupported, uri.Target));
                }
            });

    enum Targets
    {
        // Replaces each target that isn't a URI with an address that is one
        Replace,

        // Puts back the targets that were replaced
        PutBack,

        // Replaces them again, with the same addresses as before
        ReplaceAgain,
    }

    static bool IsMalformed(string target) => target.Length == 0 || !Uri.TryCreate(target, UriHelper.RelativeOrAbsolute, out _);

    // Every part with relationships goes through this when a package is opened, and nearly none has such a target. So
    // they are only read into a document, to replace the target, once there is one.
    static bool HasMalformedTarget(IPackagePart part)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = XmlReader.Create(
            stream,
            new()
            {
                // As for the document
                DtdProcessing = DtdProcessing.Parse,
                MaxCharactersFromEntities = 10_000_000,
                XmlResolver = null
            });

        while (reader.Read())
        {
            if (reader is
                {
                    NodeType: XmlNodeType.Element,
                    HasAttributes: true,
                    LocalName: relationshipTagName
                } &&
                string.Equals(reader.GetAttribute(targetModeAttributeName), nameof(TargetMode.External), StringComparison.Ordinal) &&
                IsMalformed(reader.GetAttribute(targetAttributeName) ?? string.Empty))
            {
                return true;
            }
        }

        return false;
    }

    static XDocument? WalkRelationships(IPackagePart part, RewrittenUriCollection uris, Targets targets)
    {
        if (targets == Targets.Replace && !HasMalformedTarget(part))
        {
            return null;
        }

        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = new StreamReader(stream);

        var doc = XDocument.Load(reader);
        var changed = false;

        if (doc.Root is null)
        {
            return null;
        }

        if (string.Equals(relationshipsTagName, doc.Root.Name.LocalName, StringComparison.Ordinal)
            && string.Equals(relationshipNamespaceUri, doc.Root.Name.Namespace.NamespaceName, StringComparison.Ordinal))
        {
            foreach (var child in doc.Root.Descendants(XName.Get(relationshipTagName, relationshipNamespaceUri)))
            {
                if (Update(child, uris, targets))
                {
                    changed = true;
                }
            }
        }

        return changed ? doc : null;
    }

    static bool Update(XElement child, RewrittenUriCollection uris, Targets targets)
    {
        if (!Enum.TryParse<TargetMode>(child.Attribute(targetModeAttributeName)?.Value, out var targetMode))
        {
            return false;
        }

        if (targetMode != TargetMode.External)
        {
            return false;
        }

        var target = child.Attribute(targetAttributeName)?.Value ?? string.Empty;
        var id = child.Attribute(idAttributeName)?.Value;

        if (id.IsNullOrEmpty())
        {
            return false;
        }

        if (targets == Targets.Replace)
        {
            if (!IsMalformed(target))
            {
                return false;
            }

            var updated = uris.Register(id, target);

            child.SetAttributeValue(targetAttributeName, updated.Rewritten);
            return true;
        }

        if (!uris.TryGetValue(id, out var existing))
        {
            return false;
        }

        if (targets == Targets.PutBack)
        {
            if (!string.Equals(existing.Rewritten, target, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            child.SetAttributeValue(targetAttributeName, existing.Target);
            return true;
        }

        if (!string.Equals(existing.Target, target, StringComparison.Ordinal))
        {
            return false;
        }

        child.SetAttributeValue(targetAttributeName, existing.Rewritten);
        return true;
    }

    sealed class MalformedUriHandlingPackage(IPackageFeature package, IFeatureCollection features, IRelationshipFilterFeature relationships, bool copyBeforeWriting) : DelegatingPackageFeature(package),
        IDisposable
    {
        readonly Dictionary<Uri, RewrittenUriCollection?> rewritten = [];

        // Whether the package was opened for reading and still reads what it was opened on
        bool copyBeforeWriting = copyBeforeWriting;

        public override PackageCapabilities Capabilities => base.Capabilities | PackageCapabilities.MalformedUri;

        public override IPackagePart GetPart(Uri uriTarget)
            => WrapPartIfNeeded(base.GetPart(uriTarget));

        IPackagePart WrapPartIfNeeded(IPackagePart part)
        {
            var uriTarget = part.Uri;

            if (rewritten.ContainsKey(uriTarget))
            {
                return part;
            }

            if (!PackUriHelper.IsRelationshipPartUri(uriTarget) && PackUriHelper.GetRelationshipPartUri(uriTarget) is { } relationshipUri && PartExists(relationshipUri))
            {
                var relationshipPart = base.GetPart(relationshipUri);
                var known = new RewrittenUriCollection();

                if (WalkRelationships(relationshipPart, known, Targets.Replace) is { } doc)
                {
                    WriteStream(relationshipPart, doc);
                    rewritten[uriTarget] = known;
                    return part;
                }
            }

            rewritten[uriTarget] = null;
            return part;
        }

        void WriteStream(IPackagePart relationshipPart, XDocument doc)
        {
            var canWrite = Package.FileOpenAccess.HasFlag(FileAccess.Write);

            if (!canWrite)
            {
                // The first target that is replaced in a package that was opened for reading. From here on the
                // package reads a copy, and what it was opened on is left as it is.
                if (copyBeforeWriting)
                {
                    copyBeforeWriting = false;
                    features.UseCopyOfStream();
                }

                base.Reload(access: FileAccess.ReadWrite);
            }

            using (var stream = relationshipPart.GetStream(FileMode.Create, FileAccess.Write))
            {
                stream.SetLength(0);
                doc.Save(stream);
            }

            if (!canWrite)
            {
                base.Reload();
            }
        }

        public override void DeletePart(Uri uri)
        {
            rewritten.Remove(uri);
            base.DeletePart(uri);
        }

        public override IEnumerable<IPackagePart> GetParts()
        {
            foreach (var part in base.GetParts())
            {
                yield return WrapPartIfNeeded(part);
            }
        }

        // Saving writes the relationships as the package has them, so with the addresses that were made up. The
        // targets are put back before it. Nothing is written after it, so that what was saved stays as it is:
        // Reading replaces them again, once the package needs that.
        public override void Save()
        {
            PutBackTargets();
            base.Save();
        }

        // Closing the package and opening it again saves it too, for example at the end of cloning
        public override void Reload(FileMode? mode = null, FileAccess? access = null)
        {
            var hasTargets = Capabilities.HasFlag(PackageCapabilities.Reload) && PutBackTargets();

            base.Reload(mode, access);

            // When the package is only read from here on, it can't replace the targets again in what it was opened
            // on, and they have to stay there. So it reads a copy of that instead, which is opened for writing
            // first, to replace them in it.
            if (hasTargets &&
                Package.FileOpenAccess == FileAccess.Read &&
                features.UseCopyOfStream())
            {
                foreach (var malformed in rewritten)
                {
                    if (malformed.Value is { } uris)
                    {
                        ReplaceTargetsAgain(malformed.Key, uris);
                    }
                }

                base.Reload(access: FileAccess.Read);
            }
        }

        void IDisposable.Dispose() => PutBackTargets();

        // Returns whether any target of this package was replaced
        bool PutBackTargets()
        {
            if (Package.FileOpenAccess == FileAccess.Read)
            {
                return false;
            }

            var hasTargets = false;
            var isWritten = false;

            foreach (var malformed in rewritten)
            {
                if (malformed.Value is not { } uris)
                {
                    continue;
                }

                hasTargets = true;

                if (uris.ArePutBack)
                {
                    continue;
                }

                if (!isWritten)
                {
                    // When a relationship of a part was added or removed, the package writes all of them again
                    // when it is saved or closed, and that would replace the targets that are put back here
                    relationships.WriteChangedRelationships();
                    isWritten = true;
                }

                WriteTargets(malformed.Key, uris, Targets.PutBack);
                uris.ArePutBack = true;
            }

            return hasTargets;
        }

        // Called before the package reads the relationships of a part, which it does again each time it was
        // opened again, but not before something asks for them or changes them
        internal void Reading(Uri partUri)
        {
            if (Package.FileOpenAccess != FileAccess.Read &&
                rewritten.TryGetValue(partUri, out var uris) &&
                uris is not null)
            {
                ReplaceTargetsAgain(partUri, uris);
            }
        }

        void ReplaceTargetsAgain(Uri partUri, RewrittenUriCollection uris)
        {
            if (uris.ArePutBack)
            {
                WriteTargets(partUri, uris, Targets.ReplaceAgain);
                uris.ArePutBack = false;
            }
        }

        void WriteTargets(Uri partUri, RewrittenUriCollection uris, Targets targets)
        {
            var relationshipUri = PackUriHelper.GetRelationshipPartUri(partUri);

            // All the relationships of the part may have been removed
            if (!PartExists(relationshipUri))
            {
                return;
            }

            var relationshipPart = base.GetPart(relationshipUri);

            if (WalkRelationships(relationshipPart, uris, targets) is { } doc)
            {
                using var stream = relationshipPart.GetStream(FileMode.Create, FileAccess.Write);
                stream.SetLength(0);
                doc.Save(stream);
            }
        }

        internal void Filter(PackageRelationshipBuilder relationship)
        {
            if (this.rewritten.TryGetValue(relationship.PartUri, out var rewritten) && rewritten is not null && rewritten.TryGetValue(relationship.Id, out var known))
            {
                relationship.TargetUri = known;
            }
        }

        // A target that another package replaced can be given to this one, for example when a document is
        // cloned or a link is copied. It is put back when this package is saved, like its own.
        internal void Created(PackageRelationshipBuilder relationship)
        {
            if (relationship.TargetUri is not RewrittenUri uri)
            {
                return;
            }

            if (!rewritten.TryGetValue(relationship.PartUri, out var uris) || uris is null)
            {
                rewritten[relationship.PartUri] = uris = [];
            }

            uris[relationship.Id] = uri;
        }
    }

#if NET
    sealed class RewrittenUri(string uriString, string original) : Uri(uriString),
        ISpanFormattable
#else
    sealed class RewrittenUri(string uriString, string original) : Uri(uriString)
#endif
    {
        public string Target { get; } = original;

        public string Rewritten => OriginalString;

        public override string ToString() => Target;

#if NET
        // Uri writes itself into text without calling ToString, so $"{uri}" and string.Format had the
        // address that was made up
        bool ISpanFormattable.TryFormat(Span<char> destination, out int charsWritten, ReadOnlySpan<char> format, IFormatProvider? provider)
        {
            if (Target.TryCopyTo(destination))
            {
                charsWritten = Target.Length;
                return true;
            }

            charsWritten = 0;
            return false;
        }
#endif
    }

    class RewrittenUriCollection : Dictionary<string, RewrittenUri>
    {
        // Whether the part that holds the relationships has the targets, and not the addresses that replace them
        public bool ArePutBack { get; set; }

        public RewrittenUri Register(string id, string target)
        {
            var replacement = new RewrittenUri($"rewritten://{Guid.NewGuid()}", target);
            Add(id, replacement);
            return replacement;
        }
    }
}
