// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;

/// <summary>
/// 1.16 only one of a group attributes can exist
/// </summary>
class AttributeMutualExclusive : SemanticConstraint
{
    readonly OpenXmlQualifiedName[] attributes;

    public AttributeMutualExclusive(OpenXmlQualifiedName attribute)
        : this([attribute])
    {
    }

    public AttributeMutualExclusive(OpenXmlQualifiedName attribute1, OpenXmlQualifiedName attribute2)
        : this([attribute1, attribute2])
    {
    }

    public AttributeMutualExclusive(OpenXmlQualifiedName attribute1, OpenXmlQualifiedName attribute2, OpenXmlQualifiedName attribute3)
        : this([attribute1, attribute2, attribute3])
    {
    }

    public AttributeMutualExclusive(OpenXmlQualifiedName attribute1, OpenXmlQualifiedName attribute2, OpenXmlQualifiedName attribute3, OpenXmlQualifiedName attribute4)
        : this([attribute1, attribute2, attribute3, attribute4])
    {
    }

    public AttributeMutualExclusive(OpenXmlQualifiedName attribute1, OpenXmlQualifiedName attribute2, OpenXmlQualifiedName attribute3, OpenXmlQualifiedName attribute4, OpenXmlQualifiedName attribute5)
        : this([attribute1, attribute2, attribute3, attribute4, attribute5])
    {
    }

    public AttributeMutualExclusive(OpenXmlQualifiedName attribute1, OpenXmlQualifiedName attribute2, OpenXmlQualifiedName attribute3, OpenXmlQualifiedName attribute4, OpenXmlQualifiedName attribute5, OpenXmlQualifiedName attribute6)
        : this([attribute1, attribute2, attribute3, attribute4, attribute5, attribute6])
    {
    }

    AttributeMutualExclusive(OpenXmlQualifiedName[] attributes)
        : base(SemanticValidationLevel.Element) => this.attributes = attributes;

    public override ValidationErrorInfo? ValidateCore(ValidationContext context)
    {
        var element = context.Stack.Current?.Element;

        if (element is null)
        {
            return null;
        }

        // Nearly always there is no error, and then nothing has to be put into text. An attribute that was loaded
        // counts without its value being created.
        var present = 0;

        foreach (var attribute in attributes)
        {
            if (TryFindAttribute(element, attribute, out var found) && found.HasValue)
            {
                present++;
            }
        }

        if (present < 2)
        {
            return null;
        }

        var allNames = new StringBuilder();
        var presentNames = new StringBuilder();
        string? lastPresentName = null;

        foreach (var attribute in attributes)
        {
            if (allNames.Length > 0)
            {
                allNames.Append(',');
            }

            allNames.Append(attribute);

            if (!TryFindAttribute(element, attribute, out var found) || !found.HasValue)
            {
                continue;
            }

            if (lastPresentName is not null)
            {
                if (presentNames.Length > 0)
                {
                    presentNames.Append(',');
                }

                presentNames.Append(lastPresentName);
            }

            lastPresentName = found.Property.QName.ToString();
        }

        return new()
        {
            Id = "Sem_AttributeMutualExclusive",
            ErrorType = ValidationErrorType.Semantic,
            Node = element,
            Description = SR.Format(
                ValidationResources.Sem_AttributeMutualExclusive,
                presentNames.ToString(),
                lastPresentName,
                allNames.ToString()),
        };
    }
}
