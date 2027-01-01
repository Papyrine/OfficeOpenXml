/// <summary>
/// Declares the namespaces of appended content in the part it goes to.
/// </summary>
/// <remarks>
/// The elements bring their own namespaces. What doesn't is text that has a prefix in it:
/// <c>mc:Choice Requires="wps"</c> and <c>mc:Ignorable="w14 w15"</c>. Word takes a document for
/// corrupt when one of those isn't declared.
/// </remarks>
static class NamespaceImporter
{
    internal static void Merge(OpenXmlPartRootElement? from, OpenXmlPartRootElement to, IEnumerable<OpenXmlElement> content)
    {
        if (from == null)
        {
            return;
        }

        var ignorable = Split(from.MCAttributes?.Ignorable?.Value);
        var existing = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var declaration in to.NamespaceDeclarations)
        {
            existing[declaration.Key] = declaration.Value;
        }

        var merged = Split(to.MCAttributes?.Ignorable?.Value);
        var count = merged.Count;
        var conflicts = new List<KeyValuePair<string, string>>();
        foreach (var declaration in from.NamespaceDeclarations.ToList())
        {
            if (string.IsNullOrEmpty(declaration.Key))
            {
                continue;
            }

            if (!existing.TryGetValue(declaration.Key, out var uri))
            {
                to.AddNamespaceDeclaration(declaration.Key, declaration.Value);
            }
            else if (uri != declaration.Value)
            {
                conflicts.Add(declaration);
                continue;
            }

            if (ignorable.Contains(declaration.Key) &&
                !merged.Contains(declaration.Key))
            {
                merged.Add(declaration.Key);
            }
        }

        if (merged.Count > count)
        {
            SetIgnorable(to, merged);
        }

        if (conflicts.Count > 0)
        {
            foreach (var block in content)
            {
                Declare(block, conflicts, ignorable);
            }
        }
    }

    /// <summary>
    /// Declares a namespace that older versions of Word don't know, and lets them skip it.
    /// </summary>
    internal static void Ignore(OpenXmlPartRootElement root, string prefix, string uri)
    {
        var declared = root.LookupNamespace(prefix);
        if (declared == null)
        {
            root.AddNamespaceDeclaration(prefix, uri);
        }
        else if (declared != uri)
        {
            return;
        }

        var ignorable = Split(root.MCAttributes?.Ignorable?.Value);
        if (!ignorable.Contains(prefix))
        {
            ignorable.Add(prefix);
            SetIgnorable(root, ignorable);
        }
    }

    static void SetIgnorable(OpenXmlPartRootElement root, List<string> prefixes)
    {
        var attributes = root.MCAttributes;
        root.MCAttributes = new()
        {
            Ignorable = string.Join(" ", prefixes),
            MustUnderstand = attributes?.MustUnderstand,
            PreserveAttributes = attributes?.PreserveAttributes,
            PreserveElements = attributes?.PreserveElements,
            ProcessContent = attributes?.ProcessContent
        };
    }

    // The target uses a prefix for another namespace, so the content declares it for itself.
    static void Declare(OpenXmlElement block, List<KeyValuePair<string, string>> declarations, List<string> ignorable)
    {
        foreach (var declaration in declarations)
        {
            if (block.NamespaceDeclarations.All(_ => _.Key != declaration.Key))
            {
                block.AddNamespaceDeclaration(declaration.Key, declaration.Value);
            }
        }

        var ignored = declarations
            .Select(_ => _.Key)
            .Where(ignorable.Contains)
            .ToList();
        if (ignored.Count > 0 &&
            block.MCAttributes == null)
        {
            block.MCAttributes = new()
            {
                Ignorable = string.Join(" ", ignored)
            };
        }
    }

    static List<string> Split(string? prefixes) =>
        [.. (prefixes ?? "").Split([' '], StringSplitOptions.RemoveEmptyEntries)];
}
