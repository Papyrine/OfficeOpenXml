// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// Whether the package has relationships with the types of a strict document.
/// </summary>
sealed class StrictNamespaceFeature(OpenXmlPackage package)
{
    OpenXmlPackage? package = package;
    bool found;

    /// <summary>
    /// Gives the relationships of a strict document their transitional types, which are also what is written when it is saved.
    /// </summary>
    public static void Add(OpenXmlPackage package)
    {
        var resolver = package.Features.GetNamespaceResolver();

        var feature = new StrictNamespaceFeature(package);
        var alteredRelationships = new Dictionary<Uri, List<PackageRelationshipBuilder>>();

        package.Features.Set(feature);

        var relationshipFeature = package.Features.GetRequired<IRelationshipFilterFeature>();
        relationshipFeature.AddFilter(r =>
        {
            var ns = new OpenXmlNamespace(r.RelationshipType);

            if (resolver.TryGetTransitionalRelationship(ns, out var transitionalNamespace))
            {
                if (!alteredRelationships.TryGetValue(r.PartUri, out var existing))
                {
                    existing = [];
                    alteredRelationships.Add(r.PartUri, existing);
                }

                existing.Add(r);

                r.RelationshipType = transitionalNamespace.Uri;
                feature.MarkFound();
            }
        });

        package.Features.GetRequired<ISaveFeature>().Register(container =>
        {
            // The package is saved first. Relationships that are only loaded after that would be noticed too late,
            // and those of the package would keep their strict types.
            feature.EnsureAllPartsLoaded();

            if (alteredRelationships.Count == 0)
            {
                return;
            }

            if (container is OpenXmlPackage package)
            {
                if (alteredRelationships.TryGetValue(OpenXmlPackage.Uri, out var list))
                {
                    ReplaceRelationships(package.Relationships, list);
                    alteredRelationships.Remove(OpenXmlPackage.Uri);
                }
            }
            else if (container is OpenXmlPart part)
            {
                if (alteredRelationships.TryGetValue(part.Uri, out var list))
                {
                    ReplaceRelationships(part.Relationships, list);
                    alteredRelationships.Remove(part.Uri);
                }
            }
        });
    }

    /// <summary>
    /// Gets whether there are any. Loads all parts first, because their relationships aren't known until then.
    /// </summary>
    public bool Found
    {
        get
        {
            EnsureAllPartsLoaded();

            return found;
        }
    }

    // Called while the parts are loaded, so it can't load them itself
    public void MarkFound() => found = true;

    // Loading the parts loads their relationships. Only the first call does anything.
    public void EnsureAllPartsLoaded()
    {
        if (this.package is { } package)
        {
            this.package = null;
            package.LoadAllParts();
        }
    }

    static void ReplaceRelationships(IRelationshipCollection relationships, List<PackageRelationshipBuilder> list)
    {
        foreach (var toReplace in list)
        {
            // An ignored relationship was never in the collection, so nothing can have removed it, and it is still in the file.
            // Any other may have been removed since it was loaded, for example with its part, and its id may have been used again.
            if (!toReplace.IsRemoved &&
                (!relationships.Contains(toReplace.Id) || !ReferenceEquals(relationships[toReplace.Id], toReplace)))
            {
                continue;
            }

            relationships.Remove(toReplace.Id);
            relationships.Create(toReplace.TargetUri, toReplace.TargetMode, toReplace.RelationshipType, toReplace.Id);
        }
    }
}
