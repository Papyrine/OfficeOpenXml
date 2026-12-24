// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Diagnostics.CodeAnalysis;
using System.IO.Packaging;
using OfficeOpenXml;
using OfficeOpenXml.Features;
using OfficeOpenXml.Packaging;

sealed class PartRelationshipsFeature :
    IPartRelationshipsFeature,
    IReferenceRelationshipsFeature
{
    readonly OpenXmlPartContainer owner;

    Dictionary<string, OpenXmlPart>? parts;
    Dictionary<string, ReferenceRelationship>? referenceRelationships;

    public PartRelationshipsFeature(OpenXmlPartContainer owner) => this.owner = owner;

    IPartEventsFeature? Events => owner.Features.Get<IPartEventsFeature>();

    IEnumerable<OpenXmlPart> IPartRelationshipsFeature.Parts => RelationshipMap.Values;

    IDataPartsFeature LoadedDataParts => owner.Features.GetRequired<IDataPartsFeature>();

    IPartsFeature LoadedParts => owner.Features.GetRequired<IPartsFeature>();

    void IPartRelationshipsFeature.Add(OpenXmlPart part, string? id)
    {
        var loaded = LoadedParts;

        if (!loaded.Contains(part.Uri))
        {
            loaded.Add(part.Uri, part);
        }

        if (id is null || !owner.Relationships.Contains(id))
        {
            var relationship = owner.Relationships.Create(part.Uri, TargetMode.Internal, part.RelationshipType, id);
            id = relationship.Id;
        }

        Events?.OnChange(part, EventType.Creating);

        RelationshipMap[id] = part;

        Events?.OnChange(part, EventType.Created);
    }

    void Add(Dictionary<string, OpenXmlPart> parts, string uri, OpenXmlPart part)
    {
        Events?.OnChange(part, EventType.Creating);

        parts.Add(uri, part);

        Events?.OnChange(part, EventType.Created);
    }

    void IPartRelationshipsFeature.Clear()
    {
        if (Events is IPartEventsFeature events)
        {
            // A copy, because .NET Framework can't remove items while enumerating
            foreach (var (id, part) in RelationshipMap.ToList())
            {
                events.OnChange(part, EventType.Removing);
                RelationshipMap.Remove(id);
                events.OnChange(part, EventType.Removed);
            }
        }

        RelationshipMap.Clear();
    }

    int IPartRelationshipsFeature.Count => RelationshipMap.Count;

    bool IPartRelationshipsFeature.Contains(OpenXmlPart part) => RelationshipMap.ContainsValue(part);

    bool IPartRelationshipsFeature.Contains(string id) => RelationshipMap.ContainsKey(id);

    bool IPartRelationshipsFeature.TryGetPart(string id, [MaybeNullWhen(false)] out OpenXmlPart part)
        => RelationshipMap.TryGetValue(id, out part);

    Dictionary<string, OpenXmlPart> RelationshipMap
    {
        get
        {
            if (parts is null)
            {
                LoadReferencedPartsAndRelationships();
            }

            return parts;
        }
    }

    public IEnumerator<KeyValuePair<string, OpenXmlPart>> GetEnumerator() => RelationshipMap.GetEnumerator();

    void IPartRelationshipsFeature.Remove(string id)
    {
        if (RelationshipMap.TryGetValue(id, out var part))
        {
            owner.Relationships.Remove(id);

            Events?.OnChange(part, EventType.Removing);
            RelationshipMap.Remove(id);
            Events?.OnChange(part, EventType.Removed);
        }
    }

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    [MemberNotNull(nameof(parts))]
    [MemberNotNull(nameof(referenceRelationships))]
    internal void LoadReferencedPartsAndRelationships()
    {
        if (referenceRelationships is not null && parts is not null)
        {
            return;
        }

        var openXmlPackage = owner.InternalOpenXmlPackage;
        var sourcePart = owner as OpenXmlPart;
        var partLookup = LoadedParts;

        referenceRelationships = [with(StringComparer.Ordinal)];
        parts = [with(StringComparer.Ordinal)];

        var relationships = sourcePart?.Relationships ?? openXmlPackage.Relationships;

        foreach (var relationship in relationships)
        {
            if (relationship.RelationshipType == HyperlinkRelationship.RelationshipTypeConst)
            {
                // Fix bug #517956 - both internal and external hyperlinks should be loaded as HyperlinkRelationship.
                referenceRelationships.Add(relationship.Id, new HyperlinkRelationship(relationship.TargetUri, relationship.TargetMode == TargetMode.External ? true : false, relationship.Id)
                {
                    Container = owner
                });
            }
            else
            {
                if (relationship.TargetMode == TargetMode.Internal)
                {
                    if (!relationship.TargetUri.ToString().Equals("NULL", StringComparison.OrdinalIgnoreCase))
                    {
                        // Resolve the Relationship Target Uri
                        //   so the Document Part can be retrieved.

                        // when sourcePart is null, use the package root as sourceUri.
                        var sourceUri = sourcePart is null ? new("/", UriKind.Relative) : sourcePart.Uri;
                        var uriTarget = PackUriHelper.ResolvePartUri(sourceUri, relationship.TargetUri);

                        if (partLookup.TryGetPart(uriTarget, out var child))
                        {
                            // shared part, already loaded

                            // shared part should have same relationship type
                            if (child.RelationshipType != relationship.RelationshipType)
                            {
                                throw new OpenXmlPackageException(ExceptionMessages.SamePartWithDifferentRelationshipType);
                            }

                            Add(parts, relationship.Id, child);
                        }
                        else if (DataPartReferenceRelationship.IsDataPartReferenceRelationship(relationship.RelationshipType))
                        {
                            var loaded = LoadedDataParts;

                            if (!loaded.TryGetDataPart(uriTarget, out var dataPart))
                            {
                                // Load the part as MediaDataPart.
                                var packagePart = openXmlPackage.Package.GetPart(uriTarget);
                                dataPart = new MediaDataPart(openXmlPackage, packagePart);
                                loaded.Add(dataPart);
                            }

                            // Already loaded data part. Create reference relationship.
                            var referenceRelationship = DataPartReferenceRelationship.Create(owner, dataPart, relationship.RelationshipType, relationship.Id);
                            referenceRelationships.Add(relationship.Id, referenceRelationship);
                        }
                        else
                        {
                            child = CreateOpenXmlPart(relationship.RelationshipType);
                            child.MCSettings = openXmlPackage.MarkupCompatibilityProcessSettings;

                            // add it to loaded part list
                            partLookup.Add(uriTarget, child);

                            child.Load(openXmlPackage, sourcePart, uriTarget, relationship.Id);

                            Add(parts, relationship.Id, child);
                        }
                    }
                }
                else
                {
                    referenceRelationships.Add(relationship.Id, new ExternalRelationship(relationship.TargetUri, relationship.RelationshipType, relationship.Id)
                    {
                        Container = owner
                    });
                }
            }
        }
    }

    OpenXmlPart CreateOpenXmlPart(string relationshipType)
        => owner.Features.GetRequired<IPartFactoryFeature>().Create(relationshipType) ?? new ExtendedPart(relationshipType);

    Dictionary<string, ReferenceRelationship> ReferenceRelationships
    {
        get
        {
            if (referenceRelationships is null)
            {
                LoadReferencedPartsAndRelationships();
            }

            return referenceRelationships;
        }
    }

    bool IReferenceRelationshipsFeature.Remove(string id)
        => DeleteRelationship(id);

    bool IReferenceRelationshipsFeature.TryGetRelationship(string id, [MaybeNullWhen(false)] out ReferenceRelationship relationship)
        => ReferenceRelationships.TryGetValue(id, out relationship);

    HyperlinkRelationship IReferenceRelationshipsFeature.CreateHyperLink(Uri uri, bool isExternal, string? id)
    {
        LoadReferencedPartsAndRelationships();

        var relationship = CreateRelationship(HyperlinkRelationship.RelationshipTypeConst, uri, isExternal ? TargetMode.External : TargetMode.Internal, id);
        var hyperlink = new HyperlinkRelationship(relationship.TargetUri, isExternal, relationship.Id)
        {
            Container = owner,
        };
        referenceRelationships.Add(hyperlink.Id, hyperlink);
        return hyperlink;
    }

    IEnumerable<ReferenceRelationship> IReferenceRelationshipsFeature.Relationships => ReferenceRelationships.Values;

    ExternalRelationship IReferenceRelationshipsFeature.CreateExternalRelationship(string relationshipType, Uri externalUri, string? id)
    {
        LoadReferencedPartsAndRelationships();

        var relationship = CreateRelationship(relationshipType, externalUri, TargetMode.External, id);
        var external = new ExternalRelationship(relationship.TargetUri, relationship.RelationshipType, relationship.Id)
        {
            Container = owner,
        };

        referenceRelationships.Add(external.Id, external);
        return external;
    }

    IPackageRelationship CreateRelationship(string relationshipType, Uri externalUri, TargetMode mode, string? id)
    {
        if (owner is OpenXmlPart part)
        {
            return part.Features.GetRequired<IPackagePartFeature>().Part.Relationships.Create(externalUri, mode, relationshipType, id);
        }
        else if (owner is OpenXmlPackage package)
        {
            return package.Features.GetRequired<IPackageFeature>().Package.Relationships.Create(externalUri, mode, relationshipType, id);
        }
        else
        {
            throw new InvalidOperationException();
        }
    }

    bool DeleteRelationship(string id)
    {
        if (ReferenceRelationships.TryGetValue(id, out var existing))
        {
            ReferenceRelationships.Remove(id);
            existing.Container = null;

            if (owner is OpenXmlPart part)
            {
                part.Features.GetRequired<IPackagePartFeature>().Part.Relationships.Remove(id);
                return true;
            }
            else if (owner is OpenXmlPackage package)
            {
                package.Features.GetRequired<IPackageFeature>().Package.Relationships.Remove(id);
                return true;
            }
        }

        return false;
    }

    DataPartReferenceRelationship IReferenceRelationshipsFeature.CreateDataPartRelationship(string relationshipType, DataPart dataPart, string? id)
    {
        LoadReferencedPartsAndRelationships();

        var relationship = CreateRelationship(relationshipType, dataPart.Uri, TargetMode.Internal, id);
        var dataPartRelationship = DataPartReferenceRelationship.Create(owner, dataPart, relationshipType, relationship.Id);
        referenceRelationships.Add(dataPartRelationship.Id, dataPartRelationship);
        return dataPartRelationship;
    }
}
