// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;

/// <summary>
/// 3.2 Class for package-level constraint "indexed element must exist".
/// </summary>
class IndexReferenceConstraint : SemanticConstraint
{
    readonly OpenXmlQualifiedName attribute;
    readonly string refPartType;
    readonly OpenXmlQualifiedName? refElementParent;
    readonly OpenXmlQualifiedName refElement;
    readonly int indexBase;

    public IndexReferenceConstraint(OpenXmlQualifiedName attribute, string referencedPart, OpenXmlQualifiedName? referencedElementParent, OpenXmlQualifiedName referencedElement, string referencedElementName, int indexBase)
        : base(SemanticValidationLevel.Package)
    {
        this.attribute = attribute;
        refPartType = referencedPart;
        refElement = referencedElement;
        refElementParent = referencedElementParent;
        this.indexBase = indexBase;
    }

    public override SemanticValidationLevel StateScope => SemanticValidationLevel.Part;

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

        // if the attribute is omitted, semantic validation will do nothing
        if (attribute.Value is null || string.IsNullOrEmpty(attribute.Value.InnerText))
        {
            return null;
        }

        if (!int.TryParse(attribute.Value, out var index))
        {
            return null; // if attribute is not int, schema validation will cover this error.
        }

        var result = GetRefElementCount(context);

        if (index < result.Item + indexBase)
        {
            return null;
        }

        return new()
        {
            Id = "Sem_MissingIndexedElement",
            ErrorType = ValidationErrorType.Semantic,
            Node = element,
            RelatedPart = result.Part,
            RelatedNode = null,
            Description = SR.Format(
                ValidationResources.Sem_MissingIndexedElement,
                refElement, element.LocalName,
                this.attribute,
                result.Part is null ? refPartType : result.Part.PackagePart.Uri.ToString(),
                index),
        };
    }

    PartHolder<int> GetRefElementCount(ValidationContext context)
    {
        var part = GetReferencedPart(context, refPartType);

        if (part?.RootElement is null)
        {
            return new(0, null);
        }

        var result = context.State.GetOrCreate(new { part, constraint = this }, static (key, context) =>
        {
            var count = 0;

            foreach (var element in key.part.RootElement.Descendants(context.FileFormat, TraversalOptions.SelectAlternateContent))
            {
                if (key.constraint.refElement.Equals(element.QName) &&
                    (!key.constraint.refElementParent.HasValue || key.constraint.refElementParent.Value.Equals(element.Parent?.QName)))
                {
                    count++;
                }
            }

            return count;
        });

        return new(result, part);
    }
}
