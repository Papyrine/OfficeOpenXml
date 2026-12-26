// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Packaging;

namespace OfficeOpenXml.Validation;

/// <summary>
/// Defines the ValidationErrorInfo.
/// </summary>
[DebuggerDisplay("Description={Description}")]
public class ValidationErrorInfo
{
    XmlPath? xmlPath;
    OpenXmlElement? element;

    // Only the validator can set the properties
    internal ValidationErrorInfo()
    {
    }

    /// <summary>
    /// Gets the unique identifier of this error.
    /// </summary>
    public string Id { get; internal init; } = null!;

    /// <summary>
    /// Gets the type of this error.
    /// </summary>
    public ValidationErrorType ErrorType { get; internal init; }

    /// <summary>
    /// Gets the description and the suggestion on how to resolve the errors.
    /// </summary>
    public string Description { get; internal set; } = string.Empty;

    /// <summary>
    /// Gets the XmlPath information of this error.
    /// </summary>
    public XmlPath? Path
    {
        get
        {
            if (xmlPath is null)
            {
                if (element is not null)
                {
                    xmlPath = XmlPath.GetXPath(element);
                }
                else if (Part is not null)
                {
                    xmlPath = XmlPath.GetXPath(Part);
                }
            }

            return xmlPath;
        }
    }

    /// <summary>
    /// Gets the OpenXmlElement of the invalid node.
    /// </summary>
    public OpenXmlElement? Node
    {
        get => element;

        internal set
        {
            Part = value?.GetPart();
            element = value;
        }
    }

    /// <summary>
    /// Gets the part which the invalid element is in.
    /// </summary>
    public OpenXmlPart? Part
    {
        get;

        internal set
        {
            field = value;
            element = null;
            xmlPath = null;
        }
    }

    /// <summary>
    /// Gets elements related with the invalid node.
    /// </summary>
    public OpenXmlElement? RelatedNode { get; internal init; }

    /// <summary>
    /// Gets parts related with the invalid node.
    /// </summary>
    public OpenXmlPart? RelatedPart { get; internal set; }
}
