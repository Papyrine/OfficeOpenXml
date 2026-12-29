// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class RelationshipExistConstraint(OpenXmlQualifiedName attribute) : SemanticConstraint(SemanticValidationLevel.Part)
{
    public override ValidationErrorInfo? ValidateCore(ValidationContext context)
    {
        var current = context.Stack.Current;

        if (current is null)
        {
            return null;
        }

        var element = current.Element;

        if (element is null)
        {
            return null;
        }

        if (!TryFindAttribute(element, attribute, out var entry))
        {
            return null;
        }

        // if the attribute is omitted, semantic validation will do nothing
        if (entry.Value is null || entry.Value.InnerText.IsNullOrEmpty())
        {
            return null;
        }

        if (current.Part is null)
        {
            return null;
        }

        if (current.Part.PackagePart.Relationships.Contains(entry.Value.InnerText))
        {
            return null;
        }

        return new()
        {
            Id = "Sem_InvalidRelationshipId",
            ErrorType = ValidationErrorType.Semantic,
            Node = element,
            Description = SR.Format(
                ValidationResources.Sem_InvalidRelationshipId,
                entry.Value,
                entry.Property.QName),
        };
    }
}
