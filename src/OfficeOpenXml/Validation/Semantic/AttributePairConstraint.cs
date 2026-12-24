// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;

/// <summary>
/// Two attributes of one element must appear as a pair.
/// </summary>
class AttributePairConstraint : SemanticConstraint
{
    readonly string attribute1LocalName;
    readonly string attribute1Namespace;
    readonly string attribute2LocalName;
    readonly string attribute2Namespace;

    public AttributePairConstraint(string attribute1Namespace, string attribute1LocalName, string attribute2Namespace, string attribute2LocalName)
        : base(SemanticValidationLevel.Element)
    {
        this.attribute1Namespace = attribute1Namespace;
        this.attribute1LocalName = attribute1LocalName;
        this.attribute2Namespace = attribute2Namespace;
        this.attribute2LocalName = attribute2LocalName;
    }

    public override ValidationErrorInfo? ValidateCore(ValidationContext context)
    {
        var element = context.Stack.Current?.Element;

        if (element is null)
        {
            return null;
        }

        var attribute1Exist = element.GetAttributeValueEx(attribute1LocalName, attribute1Namespace) is not null;
        var attribute2Exist = element.GetAttributeValueEx(attribute2LocalName, attribute2Namespace) is not null;

        if (!(attribute1Exist ^ attribute2Exist))
        {
            return null;
        }

        return new()
        {
            Id = string.Empty,
            ErrorType = ValidationErrorType.Semantic,
            Node = element,
            Description = string.Empty,
        };
    }
}
