using OfficeOpenXml.Word;

/// <summary>
/// Gives the shapes of VML that are appended ids that are free, and points what refers to them at
/// the new ones.
/// </summary>
/// <remarks>
/// Word numbers them from the same start in every document, so two documents with an embedded
/// object nearly always have one in common. An object, a control and a linked text box find their
/// shape by it. Without this, Word can show the picture of another object.
/// </remarks>
sealed class ShapeImporter(Document target, HashSet<string> used)
{
    const string vmlNamespace = "urn:schemas-microsoft-com:vml";
    const string nextTextBox = "mso-next-textbox:#";
    const string standardType = "_x0000_t";

    readonly Dictionary<string, string> ids = new(StringComparer.Ordinal);
    readonly Dictionary<string, long> numbers = new(StringComparer.Ordinal);
    readonly Dictionary<OpenXmlPart, HashSet<string>> typesInPart = [];
    Dictionary<string, string>? existingTypes;

    /// <summary>
    /// The id of a shape, or null for other elements.
    /// </summary>
    internal static string? IdOf(OpenXmlElement element)
    {
        if (element.NamespaceUri != vmlNamespace)
        {
            return null;
        }

        return element
            .GetAttributes()
            .Where(IsId)
            .Select(_ => _.Value)
            .FirstOrDefault();
    }

    static bool IsId(OpenXmlAttribute attribute) =>
        attribute is { LocalName: "id", NamespaceUri: null or "" or vmlNamespace };

    static bool IsType(OpenXmlElement element) =>
        element is { LocalName: "shapetype", NamespaceUri: vmlNamespace };

    internal void Apply(OpenXmlElement element, OpenXmlPart to)
    {
        if (IdOf(element) is not { Length: > 0 } id)
        {
            return;
        }

        if (IsType(element))
        {
            ApplyType(element, id, to);
            return;
        }

        if (!ids.TryGetValue(id, out var mapped))
        {
            mapped = Unique(id);
            ids.Add(id, mapped);
        }

        SetId(element, id, mapped);
    }

    static void SetId(OpenXmlElement element, string id, string mapped)
    {
        if (mapped != id)
        {
            var attribute = element.GetAttributes().First(IsId);
            element.SetAttribute(new(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, mapped));
        }
    }

    // What shapes have in common is written once in each part, before the first one that has it. Word
    // knows the standard ones by their id, and takes a document for corrupt when the picture for a
    // bullet names one that isn't standard and isn't next to it.
    void ApplyType(OpenXmlElement type, string id, OpenXmlPart to)
    {
        var existing = existingTypes ??= ReadTypes();
        if (!IsStandard(id))
        {
            if (!ids.TryGetValue(id, out var mapped))
            {
                mapped = existing.TryGetValue(id, out var definition) && definition != type.OuterXml
                    ? UniqueWithSuffix(id)
                    : id;
                ids.Add(id, mapped);
            }

            SetId(type, id, mapped);
            id = mapped;
        }

        if (!TypesIn(to).Add(id))
        {
            type.Remove();
        }
    }

    static bool IsStandard(string id) =>
        id.Length > standardType.Length &&
        id.StartsWith(standardType, StringComparison.Ordinal) &&
        id.Skip(standardType.Length).All(_ => _ is >= '0' and <= '9');

    HashSet<string> TypesIn(OpenXmlPart part)
    {
        if (!typesInPart.TryGetValue(part, out var types))
        {
            types = new(StringComparer.Ordinal);
            typesInPart.Add(part, types);
        }

        return types;
    }

    Dictionary<string, string> ReadTypes()
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var root in target.Stories.Append(target.MainPart.NumberingDefinitionsPart?.Numbering))
        {
            if (root?.OpenXmlPart is not { } part)
            {
                continue;
            }

            foreach (var element in root.Descendants())
            {
                if (IsType(element) &&
                    IdOf(element) is { } id)
                {
                    result[id] = element.OuterXml;
                    TypesIn(part).Add(id);
                }
            }
        }

        return result;
    }

    // The next free number, as Word would have given it.
    string Unique(string id)
    {
        if (used.Add(id))
        {
            return id;
        }

        var start = id.Length;
        while (start > 0 &&
               id[start - 1] is >= '0' and <= '9')
        {
            start--;
        }

        var digits = id.Substring(start);
        return long.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out var number)
            ? Next(id.Substring(0, start), number)
            : UniqueWithSuffix(id);
    }

    string UniqueWithSuffix(string id) =>
        Next(id + "_", 1);

    string Next(string prefix, long number)
    {
        // Shapes come in order, so the one after the last is free as well, most of the time.
        if (numbers.TryGetValue(prefix, out var last))
        {
            number = Math.Max(number, last);
        }

        string next;
        do
        {
            number++;
            next = prefix + number.ToString(CultureInfo.InvariantCulture);
        }
        while (!used.Add(next));

        numbers[prefix] = number;
        return next;
    }

    /// <summary>
    /// Points the references in appended content at the shapes that got another id. They can come
    /// before the shape.
    /// </summary>
    internal void Follow(OpenXmlElement root)
    {
        if (ids.All(_ => _.Key == _.Value))
        {
            return;
        }

        foreach (var element in root.Descendants())
        {
            if (!element.HasAttributes)
            {
                continue;
            }

            foreach (var attribute in element.GetAttributes())
            {
                if (attribute.Value is { } value &&
                    Follow(attribute.LocalName, value) is { } followed &&
                    followed != value)
                {
                    element.SetAttribute(new(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, followed));
                }
            }
        }
    }

    string? Follow(string name, string value)
    {
        switch (name)
        {
            case "ShapeID" or "shapeid":
                return New(value);
            case "type" or "idref" or "idsrc" or "iddest" or "idcntr" when value is ['#', ..]:
                return "#" + New(value.Substring(1));
            case "style":
            {
                var start = value.IndexOf(nextTextBox, StringComparison.Ordinal);
                if (start < 0)
                {
                    return null;
                }

                start += nextTextBox.Length;
                var end = start;
                while (end < value.Length &&
                       value[end] != ';')
                {
                    end++;
                }

                var length = end - start;
                return value.Remove(start, length).Insert(start, New(value.Substring(start, length)));
            }
            default:
                return null;
        }
    }

    string New(string id) =>
        ids.TryGetValue(id, out var mapped) ? mapped : id;
}
