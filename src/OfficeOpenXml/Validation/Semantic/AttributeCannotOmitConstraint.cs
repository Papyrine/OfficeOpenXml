// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class AttributeCannotOmitConstraint(OpenXmlQualifiedName attribute) : SemanticConstraint(SemanticValidationLevel.Element)
{
    public override ValidationErrorInfo? ValidateCore(ValidationContext context)
    {
        var element = context.Stack.Current?.Element;

        if (element is null)
        {
            return null;
        }

        if (!TryFindAttribute(element, attribute, out var entry))
        {
            return null;
        }

        if (entry.Value is not null)
        {
            return null;
        }

        return new()
        {
            Id = "Sem_MissRequiredAttribute",
            ErrorType = ValidationErrorType.Schema,
            Node = element,
            Description = SR.Format(ValidationResources.Sch_MissRequiredAttribute, entry.Property.QName),
        };
    }
}
