namespace OfficeOpenXml.Html;

/// <summary>
/// Mints an explicit, deterministic relationship id for a part or an external link. The default id
/// <c>AddNewPart</c> and <c>AddHyperlinkRelationship</c> assign is random, which breaks deterministic
/// packaging for consumers relying on reproducible output.
/// </summary>
static class PartRelationshipId
{
    // Kept between calls, because a workbook is filled one cell at a time. Reading every relationship
    // of the part for each link took longer with each link that was already there.
    static ConditionalWeakTable<OpenXmlPartContainer, LinkIds> linkIds = [];

    /// <summary>
    /// Prefers the bare <paramref name="baseName" /> (e.g. <c>rNumbering</c>, <c>rStyles</c>), falling back
    /// to <c>{baseName}1</c>, <c>{baseName}2</c>, ... only if it is already taken.
    /// </summary>
    internal static string Next(OpenXmlPartContainer main, string baseName)
    {
        var used = UsedIds(main);
        var number = 0;
        while (used.Contains(Id(baseName, number)))
        {
            number++;
        }

        return Id(baseName, number);
    }

    /// <summary>
    /// Adds a relationship for an external link and returns its id: <c>rLink</c>, <c>rLink1</c>,
    /// <c>rLink2</c>, ... leaving out the ones that are already taken.
    /// </summary>
    internal static string AddLink(OpenXmlPartContainer part, Uri uri)
    {
        var id = linkIds.GetValue(part, _ => new(_)).Next();
        try
        {
            part.AddHyperlinkRelationship(uri, true, id);
            return id;
        }
        // The caller can have used the id since the ones in the part were read. There is no way to ask
        // whether an id is free that doesn't throw when it is, which it nearly always is.
        catch (Exception) when (UsedIds(part).Contains(id))
        {
            linkIds.Remove(part);
            return AddLink(part, uri);
        }
    }

    static HashSet<string> UsedIds(OpenXmlPartContainer part)
    {
        var used = new HashSet<string>(StringComparer.Ordinal);
        foreach (var pair in part.Parts)
        {
            used.Add(pair.RelationshipId);
        }

        foreach (var relationship in part.ExternalRelationships)
        {
            used.Add(relationship.Id);
        }

        foreach (var relationship in part.HyperlinkRelationships)
        {
            used.Add(relationship.Id);
        }

        foreach (var relationship in part.DataPartReferenceRelationships)
        {
            used.Add(relationship.Id);
        }

        return used;
    }

    static string Id(string baseName, int number) =>
        number == 0 ? baseName : $"{baseName}{number}";

    sealed class LinkIds
    {
        const string baseName = "rLink";

        // The ones in the part to skip, which are few: the ids of a document from Word are like rId1.
        // An id that was given out isn't added, because the number is past it.
        HashSet<string> used;
        int number;

        public LinkIds(OpenXmlPartContainer part)
        {
            used = UsedIds(part);
            used.RemoveWhere(_ => !_.StartsWith(baseName, StringComparison.Ordinal));
            used.TrimExcess();
        }

        public string Next()
        {
            while (true)
            {
                var id = Id(baseName, number);
                number++;
                if (!used.Contains(id))
                {
                    return id;
                }
            }
        }
    }
}
