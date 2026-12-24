// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;
using OfficeOpenXml.Validation;

/// <summary>
/// Hold expected children for error reporting.
/// </summary>
class ExpectedChildren
{
    List<OpenXmlSchemaType>? elements;
    List<string>? xsdanyNamespaces;

    /// <summary>
    /// Add a known element of the child.
    /// </summary>
    /// <param name="type"></param>
    public void Add(OpenXmlSchemaType type)
    {
        // No lock, not safe for multi-thread
        elements ??= [];

        elements.Add(type);
    }

    /// <summary>
    /// Add namespace string of xsd:any child.
    /// </summary>
    /// <param name="namesapceForXsdany"></param>
    public void Add(string namesapceForXsdany)
    {
        // No lock, not safe for multi-thread
        xsdanyNamespaces ??= [];

        xsdanyNamespaces.Add(namesapceForXsdany);
    }

    /// <summary>
    /// Add all expected children from another ExpectedChildren.
    /// </summary>
    /// <param name="expectedChildren"></param>
    internal void Add(ExpectedChildren expectedChildren)
    {
        if (expectedChildren.elements is not null &&
            expectedChildren.elements.Count > 0)
        {
            // No lock, not safe for multi-thread
            elements ??= [];

            foreach (var id in expectedChildren.elements)
            {
                elements.Add(id);
            }
        }

        if (expectedChildren.xsdanyNamespaces is not null &&
            expectedChildren.xsdanyNamespaces.Count > 0)
        {
            // No lock, not safe for multi-thread
            xsdanyNamespaces ??= [];

            foreach (var ns in expectedChildren.xsdanyNamespaces)
            {
                xsdanyNamespaces.Add(ns);
            }
        }
    }

    /// <summary>
    /// Gets the count of required children elements.
    /// </summary>
    internal int Count
    {
        get
        {
            var count = 0;
            if (elements is not null)
            {
                count = elements.Count;
            }

            if (xsdanyNamespaces is not null)
            {
                count += xsdanyNamespaces.Count;
            }

            return count;
        }
    }

    /// <summary>
    /// Returns the list of expected children message used in error reporting.
    /// </summary>
    /// <param name="parent">The parent element. Used to map ElementTypeId to element name for child element.</param>
    /// <returns>The Fmt_ListOfPossibleElements sub string to be used in error reporting.</returns>
    [System.Diagnostics.CodeAnalysis.SuppressMessage("Maintainability", "CA1508:Avoid dead conditional code", Justification = "Needs refactoring")]
    internal string GetExpectedChildrenMessage(OpenXmlElement parent)
    {
        if (elements is not null || xsdanyNamespaces is not null)
        {
            Debug.Assert((elements is not null && elements.Count > 0) || (xsdanyNamespaces is not null && xsdanyNamespaces.Count > 0));

            var childrenNames = new List<string>();

            if (elements is not null)
            {
                foreach (var child in parent.Metadata.Children.Elements)
                {
                    if (elements.Contains(child.Type))
                    {
                        // <namespace:localname>, use InvariantCulture
                        childrenNames.Add(SR.Format(ValidationResources.Fmt_ElementName, child.Type.Name.Namespace.Uri, child.Type.Name.Name));
                    }
                }
            }

            if (xsdanyNamespaces is not null)
            {
                foreach (var namespaceForXsdany in xsdanyNamespaces)
                {
                    childrenNames.Add(SR.Format(ValidationResources.Fmt_AnyElementInNamespace, namespaceForXsdany));
                }
            }

            return SR.Format(ValidationResources.Fmt_ListOfPossibleElements, string.Join(ValidationResources.Fmt_ElementNameSeparator, childrenNames));
        }

        return string.Empty;
    }

    internal void Clear()
    {
        elements?.Clear();

        xsdanyNamespaces?.Clear();
    }
}
