// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml;
using OfficeOpenXml;

class MCContext
{
    static readonly char[] separator = [' '];

    internal delegate string? LookupNamespace(string prefix);

    readonly IOpenXmlNamespaceResolver resolver;
    readonly Stack<string> currentIgnorable;
    readonly Stack<XmlQualifiedName> currentPreserveAttr;
    readonly Stack<XmlQualifiedName> currentPreserveEle;
    readonly Stack<XmlQualifiedName> currentProcessContent;

    readonly Stack<int> pushedIgnor;
    readonly Stack<int> pushedPa;
    readonly Stack<int> pushedPe;
    readonly Stack<int> pushedPc;
    readonly bool noExceptionOnError;

    internal MCContext(IOpenXmlNamespaceResolver resolver)
    {
        this.resolver = resolver;
        currentIgnorable = new();
        currentPreserveAttr = new();
        currentPreserveEle = new();
        currentProcessContent = new();

        pushedIgnor = new();
        pushedPa = new();
        pushedPc = new();
        pushedPe = new();
    }

    internal MCContext(IOpenXmlNamespaceResolver resolver, bool exceptionOnError)
        : this(resolver) => noExceptionOnError = !exceptionOnError;

    internal LookupNamespace? LookupNamespaceDelegate { get; set; }

    #region methods to maintain the MC Context
    internal void PushMCAttributes(MarkupCompatibilityAttributes attr)
    {
        pushedIgnor.Push(PushIgnorable(attr));
        pushedPa.Push(PushPreserveAttribute(attr));
        pushedPe.Push(PushPreserveElement(attr));
        pushedPc.Push(PushProcessContent(attr));
    }

    internal void PopMCAttributes()
    {
        PopIgnorable(pushedIgnor.Pop());
        PopPreserveAttribute(pushedPa.Pop());
        PopPreserveElement(pushedPe.Pop());
        PopProcessContent(pushedPc.Pop());
    }

    /// <summary>
    /// This method is for MC validation use. Only push Ignorable and ProcessContent.
    /// </summary>
    /// <param name="attr"></param>
    /// <param name="lookupNamespaceDelegate"></param>
    internal void PushMCAttributes2(MarkupCompatibilityAttributes? attr, LookupNamespace lookupNamespaceDelegate)
    {
        LookupNamespaceDelegate = lookupNamespaceDelegate;

        pushedIgnor.Push(PushIgnorable(attr));
        pushedPc.Push(PushProcessContent(attr));
    }

    /// <summary>
    /// This method is for MC validation use only.
    /// </summary>
    internal void PopMCAttributes2()
    {
        PopIgnorable(pushedIgnor.Pop());
        PopProcessContent(pushedPc.Pop());
    }

    /// <summary>
    /// This method is called by ParseQNameList() and ParsePrefixList().
    /// </summary>
    /// <param name="value">The value of the attribute.</param>
    /// <returns>True to stop parsing; False to continue.</returns>
    internal delegate bool OnInvalidValue(string value);

    internal static string[] GetPrefixes(string? value)
    {
        if (value is null)
        {
            return [];
        }

        return value.Split(separator, StringSplitOptions.RemoveEmptyEntries);
    }

    internal IEnumerable<string> ParsePrefixList(string ignorable, OnInvalidValue onInvalidPrefix)
    {
        var prefixes = GetPrefixes(ignorable);

        foreach (var prefix in prefixes)
        {
            var ns = LookupNamespaceDelegate?.Invoke(prefix);
            if (ns.IsNullOrEmpty())
            {
                if (onInvalidPrefix(ignorable))
                {
                    yield break;
                }
                else
                {
                    continue;
                }
            }

            yield return ns;
        }
    }

    internal IEnumerable<XmlQualifiedName> ParseQNameList(string qnameList, OnInvalidValue onInvalidQName)
    {
        Debug.Assert(!string.IsNullOrEmpty(qnameList));

        var qnames = GetPrefixes(qnameList);

        foreach (var qname in qnames)
        {
            var items = qname.Split(':');
            if (items.Length != 2)
            {
                if (onInvalidQName(qnameList))
                {
                    yield break;
                }
                else
                {
                    continue;
                }
            }

            var ns = LookupNamespaceDelegate?.Invoke(items[0]);
            if (ns.IsNullOrEmpty())
            {
                if (onInvalidQName(qnameList))
                {
                    yield break;
                }
                else
                {
                    continue;
                }
            }

            yield return new(items[1], ns);
        }
    }

    #endregion

    #region Exposed functions
    internal bool HasIgnorable() => currentIgnorable.Count > 0;

    internal bool IsIgnorableNs(in OpenXmlNamespace ns)
    {
        if (currentIgnorable.Count == 0)
        {
            return false;
        }

        if (ns.IsEmpty)
        {
            return false;
        }

        if (currentIgnorable.Contains(ns.Uri))
        {
            return true;
        }
        else
        {
            return false;
        }
    }

    internal bool IsPreservedAttribute(in OpenXmlQualifiedName qname) => ContainsQName(qname, currentPreserveAttr);

    internal bool IsPreservedElement(in OpenXmlQualifiedName qname) => ContainsQName(qname, currentPreserveEle);

    internal bool IsProcessContent(in OpenXmlQualifiedName qname) => ContainsQName(qname, currentProcessContent);

    internal bool IsProcessContent(OpenXmlElement element) =>
        // TODO: performance tuning
        ContainsQName(element.QName, currentProcessContent);

    internal AttributeAction GetAttributeAction(in OpenXmlQualifiedName qname, FileFormatVersions format)
    {
        if (format == (FileFormatVersions.Office2010 | FileFormatVersions.Office2007) || format.All())
        {
            return AttributeAction.Normal;
        }

        if (qname.Namespace.IsEmpty)
        {
            return AttributeAction.Normal;
        }

        if (resolver.HasVersion(qname.Namespace, format))
        {
            return AttributeAction.Normal;
        }

        if (!IsIgnorableNs(qname.Namespace))
        {
            return AttributeAction.Normal;
        }

        if (IsPreservedAttribute(qname))
        {
            return AttributeAction.Normal;
        }

        return AttributeAction.Ignore;
    }

    internal ElementAction GetElementAction(OpenXmlElement element, FileFormatVersions format)
    {
        if (format == (FileFormatVersions.Office2010 | FileFormatVersions.Office2007) || format.All())
        {
            return ElementAction.Normal;
        }

        if (element is AlternateContent)
        {
            return ElementAction.ACBlock;
        }

        if (element.IsInVersion(format))
        {
            return ElementAction.Normal;
        }

        if (IsIgnorableNs(element.QName.Namespace))
        {
            if (IsPreservedElement(element.QName))
            {
                return ElementAction.Normal;
            }

            if (IsProcessContent(element.QName))
            {
                return ElementAction.ProcessContent;
            }

            return ElementAction.Ignore;
        }

        return ElementAction.Normal;
    }
    #endregion

    #region private methods
    static bool ContainsQName(in OpenXmlQualifiedName input, Stack<XmlQualifiedName> stack)
    {
        var qname = new XmlQualifiedName(input.Name, input.Namespace.Uri);

        foreach (var qn in stack)
        {
            if (qn == qname ||
                (qn.Name == "*" && qn.Namespace == input.Namespace.Uri))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// This method is called by ParseIgnorable() and ParseProcessContent().
    /// </summary>
    /// <param name="value">The value of the attribute.</param>
    /// <returns>True to stop parsing; False to continue.</returns>
    bool OnMcContextError(string value)
    {
        if (noExceptionOnError)
        {
            return false;
        }
        else
        {
            throw new InvalidMCContentException(SR.Format(ExceptionMessages.UnknowMCContent, value));
        }
    }

    int PushIgnorable(MarkupCompatibilityAttributes? attr)
    {
        var ret = 0;
        if (attr is not null && attr.Ignorable is not null && !attr.Ignorable.Value.IsNullOrEmpty())
        {
            foreach (var ns in ParsePrefixList(attr.Ignorable.Value, OnMcContextError))
            {
                currentIgnorable.Push(ns);
                ret++;
            }
        }

        return ret;
    }

    int PushQName(Stack<XmlQualifiedName> stack, string value)
    {
        var ret = 0;

        foreach (var qn in ParseQNameList(value, OnMcContextError))
        {
            stack.Push(qn);
            ret++;
        }

        return ret;
    }

    int PushPreserveAttribute(MarkupCompatibilityAttributes attr)
    {
        var ret = 0;
        if (attr is not null && attr.PreserveAttributes is not null && !attr.PreserveAttributes.Value.IsNullOrEmpty())
        {
            ret = PushQName(currentPreserveAttr, attr.PreserveAttributes.Value);
        }

        return ret;
    }

    int PushPreserveElement(MarkupCompatibilityAttributes attr)
    {
        var ret = 0;
        if (attr is not null && attr.PreserveElements is not null && !attr.PreserveElements.Value.IsNullOrEmpty())
        {
            ret = PushQName(currentPreserveEle, attr.PreserveElements.Value);
        }

        return ret;
    }

    int PushProcessContent(MarkupCompatibilityAttributes? attr)
    {
        var ret = 0;
        if (attr is not null && attr.ProcessContent is not null && !attr.ProcessContent.Value.IsNullOrEmpty())
        {
            ret = PushQName(currentProcessContent, attr.ProcessContent.Value);
        }

        return ret;
    }

    void PopIgnorable(int count)
    {
        for (var i = 0; i < count; i++)
        {
            currentIgnorable.Pop();
        }
    }

    void PopPreserveAttribute(int count)
    {
        for (var i = 0; i < count; i++)
        {
            currentPreserveAttr.Pop();
        }
    }

    void PopPreserveElement(int count)
    {
        for (var i = 0; i < count; i++)
        {
            currentPreserveEle.Pop();
        }
    }

    void PopProcessContent(int count)
    {
        for (var i = 0; i < count; i++)
        {
            currentProcessContent.Pop();
        }
    }
    #endregion

    #region Helper functions
    internal OpenXmlCompositeElement? GetContentFromACBlock(AlternateContent acblk, FileFormatVersions format)
    {
        Debug.Assert(format != FileFormatVersions.Office2007.AndLater());

        foreach (var choice in acblk.ChildElements.OfType<AlternateContentChoice>())
        {
            if (choice.Requires is null)
            {
                // should we throw exception here?
                continue;
            }

            var reqs = choice.Requires.InnerText?.Trim();
            if (reqs.IsNullOrEmpty())
            {
                // should we throw exception here?
                continue;
            }

            var chooce = true;
            foreach (var req in GetPrefixes(reqs))
            {
                // fix bug 537858
                // the LookupNamespaceDeleget is from xmlReader
                // bug when we try to GetContentFromACBlock, the reader has already moved to the next element of ACB
                // so we should use the element's LookupNamespace function to find it
                // string ns = LookupNamespaceDelegate(req);
                var uri = choice.LookupNamespace(req);

                if (uri is null)
                {
                    if (noExceptionOnError)
                    {
                        chooce = false;
                        break;
                    }
                    else
                    {
                        throw new InvalidMCContentException(SR.Format(ExceptionMessages.UnknowMCContent, req));
                    }
                }

                var ns = new OpenXmlNamespace(uri);

                if (!resolver.HasVersion(ns, format))
                {
                    chooce = false;
                    break;
                }
            }

            if (chooce)
            {
                return choice;
            }
        }

        var fallback = acblk.GetFirstChild<AlternateContentFallback>();
        if (fallback is not null)
        {
            return fallback;
        }

        return null;
    }
    #endregion
}
