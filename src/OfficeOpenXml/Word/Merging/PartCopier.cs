/// <summary>
/// Copies what the relationships of appended content point at: pictures, charts, embedded files,
/// links.
/// </summary>
/// <remarks>
/// A part is copied once, however often it is used, and then shared between the parts that refer to
/// it. An id only means something in the part that declares it, so the copies get new ones.
/// </remarks>
sealed class PartCopier(MainDocumentPart source, MainDocumentPart target, ThemeFlattener flattener)
{
    readonly bool sourceIsOffice2007 = ChartDefaults.IsOffice2007(source.OpenXmlPackage);
    readonly bool targetIsOffice2007 = ChartDefaults.IsOffice2007(target.OpenXmlPackage);
    internal const string RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string officeNamespace = "urn:schemas-microsoft-com:office:office";

    readonly Dictionary<OpenXmlPart, OpenXmlPart> copies = [];
    readonly Dictionary<(OpenXmlPart From, OpenXmlPart To, string Id), string> ids = [];

    /// <summary>
    /// Points the relationship ids of one element at the part it is going to.
    /// </summary>
    internal void Apply(OpenXmlElement element, OpenXmlPart from, OpenXmlPart to)
    {
        if (!element.HasAttributes)
        {
            return;
        }

        foreach (var attribute in element.GetAttributes())
        {
            // VML has its own name for the relationship of a picture.
            if (attribute.NamespaceUri != RelationshipsNamespace &&
                attribute is not
                {
                    LocalName: "relid",
                    NamespaceUri: officeNamespace
                })
            {
                continue;
            }

            if (attribute.Value is not { Length: > 0 } id)
            {
                continue;
            }

            var mapped = Map(from, to, id);
            if (mapped != id)
            {
                element.SetAttribute(new(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, mapped));
            }
        }
    }

    string Map(OpenXmlPart from, OpenXmlPart to, string id)
    {
        var key = (from, to, id);
        if (!ids.TryGetValue(key, out var mapped))
        {
            mapped = Copy(from, to, id);
            ids[key] = mapped;
        }

        return mapped;
    }

    string Copy(OpenXmlPart from, OpenXmlPart to, string id)
    {
        if (from.TryGetPartById(id, out var part))
        {
            return to.GetIdOfPart(Copy(part, from, to));
        }

        if (from.HyperlinkRelationships.FirstOrDefault(_ => _.Id == id) is { } link)
        {
            return to.AddHyperlinkRelationship(link.Uri, link.IsExternal).Id;
        }

        if (from.ExternalRelationships.FirstOrDefault(_ => _.Id == id) is { } external)
        {
            return to.AddExternalRelationship(external.RelationshipType, external.Uri).Id;
        }

        // The source is broken here, and has to stay that way. The part it goes to can have the id,
        // and the content would then show something else.
        var free = id;
        while (PartRelationships.IsIdInUse(to, free))
        {
            free += "x";
        }

        return free;
    }

    OpenXmlPart Copy(OpenXmlPart part, OpenXmlPart from, OpenXmlPart to)
    {
        if (copies.TryGetValue(part, out var copy))
        {
            return to.AddPart(copy);
        }

        copy = to.AddPart(part);
        copies[part] = copy;
        Adjust(part, copy, []);

        if (copy is DiagramDataPart data)
        {
            MapDrawing(data, from, to);
        }

        return copy;
    }

    void Adjust(OpenXmlPart part, OpenXmlPart copy, HashSet<OpenXmlPart> adjusted)
    {
        if (!adjusted.Add(copy))
        {
            return;
        }

        // A part is copied byte for byte. The elements of a strict document are in other namespaces,
        // which only reading them translates.
        if (part.OpenXmlPackage.StrictRelationshipFound &&
            part.RootElement is { } root)
        {
            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(root.OuterXml));
            copy.FeedData(stream);
        }

        foreach (var child in part.Parts)
        {
            if (copy.TryGetPartById(child.RelationshipId, out var childCopy))
            {
                Adjust(child.OpenXmlPart, childCopy, adjusted);
            }
        }

        if (copy is ChartPart { ChartSpace: { } chart } &&
            sourceIsOffice2007 != targetIsOffice2007)
        {
            ChartDefaults.State(chart, sourceIsOffice2007);
        }

        if (!flattener.IsNeeded)
        {
            return;
        }

        if (copy is
                DiagramDataPart or
                DiagramColorsPart or
                DiagramStylePart or
                DiagramPersistLayoutPart &&
            copy.RootElement is { } diagram)
        {
            flattener.Apply(diagram);
        }

        flattener.KeepTheme(copy);
    }

    // The data of a diagram has the id of the part with the drawing that Word last made of it. It is
    // the only relationship id that isn't in the namespace for them, and it belongs to the part that
    // the diagram is in, not to the one with the data.
    void MapDrawing(DiagramDataPart data, OpenXmlPart from, OpenXmlPart to)
    {
        var extension = data
            .DataModelRoot?
            .Descendants()
            .FirstOrDefault(_ => _.LocalName == "dataModelExt");
        if (extension == null)
        {
            return;
        }

        foreach (var attribute in extension.GetAttributes())
        {
            if (attribute is { LocalName: "relId", Value: { Length: > 0 } id })
            {
                extension.SetAttribute(new(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, Map(from, to, id)));
            }
        }
    }
}
