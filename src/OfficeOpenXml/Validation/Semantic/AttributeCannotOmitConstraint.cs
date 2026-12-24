// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;

class AttributeCannotOmitConstraint : SemanticConstraint
{
    readonly OpenXmlQualifiedName attribute;

    public AttributeCannotOmitConstraint(OpenXmlQualifiedName attribute)
        : base(SemanticValidationLevel.Element) => this.attribute = attribute;

    public override ValidationErrorInfo? ValidateCore(ValidationContext context)
    {
        var element = context.Stack.Current?.Element;

        if (element is null)
        {
            return null;
        }

        if (!TryFindAttribute(element, this.attribute, out var attribute))
        {
            return null;
        }

        if (attribute.Value is not null)
        {
            return null;
        }

        return new()
        {
            Id = "Sem_MissRequiredAttribute",
            ErrorType = ValidationErrorType.Schema,
            Node = element,
            Description = SR.Format(ValidationResources.Sch_MissRequiredAttribute, attribute.Property.QName),
        };
    }
}
