// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Diagnostics.CodeAnalysis;
using OfficeOpenXml;

sealed class OpenXmlElementEqualityComparer : IEqualityComparer<OpenXmlElement>
{
    /// <summary>
    /// Gets the options regulating how equality is defined.
    /// </summary>
    internal OpenXmlElementEqualityOptions Options { get; }

    internal OpenXmlElementEqualityComparer(OpenXmlElementEqualityOptions options) => Options = options;

    /// <summary>
    /// Determines equality for two given <see cref="OpenXmlElement"/>.
    /// </summary>
    /// <param name="x">First object.</param>
    /// <param name="y">Second object.</param>
    /// <returns></returns>
    public bool Equals(OpenXmlElement? x, OpenXmlElement? y)
    {
        if (ReferenceEquals(x, y))
        {
            return true;
        }

        if (x == null || y == null)
        {
            return false;
        }

        if (x.GetType() != y.GetType())
        {
            return false;
        }

        if (!CheckAndEquateSpecialOptions(x, y))
        {
            return false;
        }

        if (x.HasChildren != y.HasChildren)
        {
            return false;
        }

        if (!PrefixAndQNameEqual(x, y, Options))
        {
            return false;
        }

        if (x is OpenXmlLeafTextElement)
        {
            if (!string.Equals(x.InnerText, y.InnerText, StringComparison.Ordinal))
            {
                return false;
            }
        }

        if (x is OpenXmlMiscNode)
        {
            if (!string.Equals(x.RawOuterXml, y.RawOuterXml, StringComparison.Ordinal))
            {
                return false;
            }
        }

        if (x is OpenXmlUnknownElement unknown)
        {
            if (!string.Equals(unknown.Text, ((OpenXmlUnknownElement) y).Text, StringComparison.Ordinal))
            {
                return false;
            }
        }

        if (x.HasChildren)
        {
            // DEVNOTE: Do not refactor this to use "simpler" for construct.
            // The indexer on ChildElement walks the linked list for each operation,
            // not maintaining state so it turns into a O(n^2) operation.
            var tChilds = x.ChildElements.GetEnumerator();
            var oChilds = y.ChildElements.GetEnumerator();

            int e1 = 0, e2 = 0;
            while (MoveNextAndTrackCount(ref tChilds, ref oChilds, ref e1, ref e2))
            {
                if (!Equals(tChilds.Current, oChilds.Current))
                {
                    return false;
                }
            }

            // Different amount of children.
            if (e1 != e2)
            {
                return false;
            }
        }

        for (var i = 0; i < x.ParsedState.Attributes.Length; i++)
        {
            var first = x.ParsedState.Attributes[i].Value;
            var second = y.ParsedState.Attributes[i].Value;

            if (first is null || second is null)
            {
                if (!ReferenceEquals(first, second))
                {
                    return false;
                }

                continue;
            }

            if (!AttributeValueEquals(first, second))
            {
                return false;
            }
        }

        return true;
    }

    // Values with the same text are equal. So are values that can both be read and are equal, such as "1" and " 1 ".
    // Reading a value that its type can't parse throws, so those are only compared by their text.
    static bool AttributeValueEquals(OpenXmlSimpleType first, OpenXmlSimpleType second)
    {
        if (string.Equals(first.InnerText, second.InnerText, StringComparison.Ordinal))
        {
            return true;
        }

        return HasValueEquality(first) && first.HasValue && second.HasValue && first.Equals(second);
    }

    // Has to give the same hash code for values that AttributeValueEquals calls equal
    static int AttributeValueHashCode(OpenXmlSimpleType value)
    {
        if (HasValueEquality(value) && value.HasValue)
        {
            return value.GetHashCode();
        }

        return StringComparer.Ordinal.GetHashCode(value.InnerText ?? string.Empty);
    }

    // A list value doesn't override Equals, so two lists with the same items aren't equal
    static bool HasValueEquality(OpenXmlSimpleType value) => value is not System.Collections.IEnumerable;

    /// <summary>
    /// Handles checking of all options that changes the behavior of equality based on options in <see cref="OpenXmlElementEqualityOptions"/>.
    /// </summary>
    bool CheckAndEquateSpecialOptions(OpenXmlElement x, OpenXmlElement y)
    {
        if (!Options.RequireParsed)
        {
            if (!x.XmlParsed && !y.XmlParsed)
            {
                return string.Equals(x.RawOuterXml, y.RawOuterXml, StringComparison.Ordinal);
            }
        }

        x.MakeSureParsed();
        y.MakeSureParsed();

        if (Options.IncludeExtendedAttributes)
        {
            if (x.ExtendedAttributes == null != (y.ExtendedAttributes == null))
            {
                return false;
            }

            if (x.ExtendedAttributes != null && y.ExtendedAttributes != null)
            {
                using var xe = x.ExtendedAttributes.GetEnumerator();
                using var ye = y.ExtendedAttributes.GetEnumerator();

                while (true)
                {
                    var xMoved = xe.MoveNext();
                    var yMoved = ye.MoveNext();

                    if (xMoved != yMoved)
                    {
                        return false; // different count
                    }

                    if (!xMoved)
                    {
                        break; // both exhausted
                    }

                    if (!xe.Current.Equals(ye.Current))
                    {
                        return false;
                    }
                }
            }
        }

        if (Options.IncludeMCAttributes)
        {
            if (x.MCAttributes == null != (y.MCAttributes == null) || (x.MCAttributes != null && !x.MCAttributes.Equals(y.MCAttributes)))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Calculates a hashcode based on the given <see cref="OpenXmlElement"/> object.
    /// </summary>
    /// <param name="obj">The object to get a hashcode for.</param>
    /// <returns></returns>
    public int GetHashCode([DisallowNull] OpenXmlElement obj)
    {
        if (obj == null)
        {
            return 0;
        }

        var hc = default(HashCode);

        if (Options.IncludeMCAttributes)
        {
            hc.Add(obj.MCAttributes);
        }

        for (var i = 0; i < obj.ParsedState.Attributes.Length; i++)
        {
            if (obj.ParsedState.Attributes[i].Value is { } value)
            {
                hc.Add(AttributeValueHashCode(value));
            }
        }

        if (obj is OpenXmlUnknownElement unknown)
        {
            hc.Add(unknown.NamespaceUri, StringComparer.Ordinal);
            hc.Add(unknown.LocalName, StringComparer.Ordinal);
            hc.Add(unknown.Text, StringComparer.Ordinal);
        }

        if (Options.IncludeExtendedAttributes)
        {
            foreach (var attr in obj.ExtendedAttributes)
            {
                hc.Add(attr);
            }
        }

        if (obj.HasChildren)
        {
            foreach (var child in obj.ChildElements)
            {
                hc.Add(child, this);
            }
        }

        return hc.ToHashCode();
    }

    static bool PrefixAndQNameEqual(OpenXmlElement x, OpenXmlElement y, OpenXmlElementEqualityOptions options)
    {
        string uri;

        if (x is OpenXmlUnknownElement)
        {
            // Unknown elements all share one metadata, which doesn't have their names
            uri = x.NamespaceUri;

            if (!string.Equals(uri, y.NamespaceUri, StringComparison.Ordinal) ||
                !string.Equals(x.LocalName, y.LocalName, StringComparison.Ordinal))
            {
                return false;
            }
        }
        else
        {
            var name = x.ParsedState.Metadata.Type.Name;

            if (!name.Equals(y.ParsedState.Metadata.Type.Name))
            {
                return false;
            }

            uri = name.Namespace.Uri;
        }

        if (options.SkipPrefixComparison)
        {
            return true;
        }

        var firstPrefix = x.LookupPrefixLocal(uri);
        var secondPrefix = y.LookupPrefixLocal(uri);

        if (string.IsNullOrEmpty(firstPrefix))
        {
            firstPrefix = x.Features.GetNamespaceResolver().LookupPrefix(uri);
        }

        if (string.IsNullOrEmpty(secondPrefix))
        {
            secondPrefix = y.Features.GetNamespaceResolver().LookupPrefix(uri);
        }

        return string.Equals(firstPrefix, secondPrefix, StringComparison.Ordinal);
    }

    static bool MoveNextAndTrackCount(ref OpenXmlElementList.Enumerator e1, ref OpenXmlElementList.Enumerator e2, ref int e1ctr, ref int e2ctr)
    {
        if (e1.MoveNext())
        {
            e1ctr++;
            if (e2.MoveNext())
            {
                e2ctr++;
                return true;
            }
        }
        else if (e2.MoveNext())
        {
            e2ctr++;
        }

        return false;
    }
}
