// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;

/// <summary>
/// 3.1 Class for package-level constraint "referenced element must exist".
/// </summary>
class ReferenceExistConstraint : SemanticConstraint
{
    readonly OpenXmlQualifiedName refAttribute;
    readonly string partPath;
    readonly OpenXmlQualifiedName element;
    readonly string elementName;
    readonly OpenXmlQualifiedName attribute;

    public ReferenceExistConstraint(OpenXmlQualifiedName refAttribute, string part, OpenXmlQualifiedName element, string elementName, OpenXmlQualifiedName attribute)
        : base(SemanticValidationLevel.Package)
    {
        Debug.Assert(!string.IsNullOrEmpty(part));

        this.refAttribute = refAttribute;
        partPath = part;
        this.element = element;
        this.elementName = elementName;
        this.attribute = attribute;
    }

    public override SemanticValidationLevel StateScope => SemanticValidationLevel.Part;

    public override ValidationErrorInfo? ValidateCore(ValidationContext context)
    {
        var element = context.Stack.Current?.Element;

        if (element is null)
        {
            return null;
        }

        if (!TryFindAttribute(element, refAttribute, out var attribute))
        {
            return null;
        }

        if (attribute.Value is null || attribute.Value.InnerText.IsNullOrEmpty())
        {
            return null;
        }

        var result = GetReferencedAttributes(context);

        if (result.Item.Contains(attribute.Value.InnerText))
        {
            return null;
        }

        return new()
        {
            Id = "Sem_MissingReferenceElement",
            ErrorType = ValidationErrorType.Semantic,
            Node = element,
            RelatedPart = result.Part,
            RelatedNode = null,
            Description = SR.Format(
                ValidationResources.Sem_MissingReferenceElement,
                elementName,
                element.LocalName,
                attribute.Property.QName,
                result.Part is null ? partPath : result.Part.PackagePart.Uri.ToString(),
                attribute.Value.InnerText),
        };
    }

    PartHolder<ICollection<string>> GetReferencedAttributes(ValidationContext context)
    {
        var part = GetReferencedPart(context, partPath);

        if (part?.RootElement is null)
        {
            return new(Array.Empty<string>(), part);
        }

        var result = context.State.GetOrCreate(new { part, constraint = this }, static (key, context) =>
        {
            var referencedAttributes = new HashSet<string>(StringComparer.Ordinal);

            foreach (var element in key.part.RootElement.Descendants(context.FileFormat, TraversalOptions.SelectAlternateContent))
            {
                if (element.QName.Equals(key.constraint.element))
                {
                    // Attributes whose value is empty string or null don't need to be cached.
                    if (TryFindAttribute(element, key.constraint.attribute, out var attribute) && attribute.Value is not null && !attribute.Value.InnerText.IsNullOrEmpty())
                    {
                        referencedAttributes.Add(attribute.Value.InnerText);
                    }
                }
            }

            return referencedAttributes;
        });

        return new(result, part);
    }
}
