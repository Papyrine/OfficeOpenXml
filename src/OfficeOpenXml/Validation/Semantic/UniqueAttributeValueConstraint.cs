// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;
using OfficeOpenXml.Validation;

/// <summary>
/// 2.3 Element's attribute value should be unique within specified type of element.
/// </summary>
class UniqueAttributeValueConstraint : SemanticConstraint
{
    readonly OpenXmlQualifiedName attribute;
    readonly OpenXmlQualifiedName? parent;
    readonly StringComparer comparer;

    public UniqueAttributeValueConstraint(OpenXmlQualifiedName attribute, bool caseSensitive, OpenXmlQualifiedName? parent)
        : base(SemanticValidationLevel.Part)
    {
        this.attribute = attribute;
        this.parent = parent;
        comparer = caseSensitive ? StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase;
    }

    public override ValidationErrorInfo? ValidateCore(ValidationContext context)
    {
        if (parent is not null)
        {
            return null;
        }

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

        var root = GetRoot(element);

        if (root is null)
        {
            return null;
        }

        var elementType = element.GetType();
        var textValues = context.State.GetOrCreate(new { elementType, root, constraint = this }, static (key, context) =>
        {
            var set = new DuplicateFinder(key.constraint.comparer);

            foreach (var e in key.root.Descendants(context.FileFormat, TraversalOptions.SelectAlternateContent))
            {
                if (e.GetType() == key.elementType)
                {
                    if (TryFindAttribute(e, key.constraint.attribute, out var eValue) && eValue.Value is not null)
                    {
                        set.Add(eValue.Value.InnerText);
                    }
                }
            }

            set.Complete();

            return set;
        });

        var isDuplicate = textValues.IsDuplicate(attribute.Value.InnerText);

        if (!isDuplicate)
        {
            return null;
        }

        return new()
        {
            Id = "Sem_UniqueAttributeValue",
            ErrorType = ValidationErrorType.Semantic,
            Node = element,
            Description = SR.Format(
                ValidationResources.Sem_UniqueAttributeValue,
                attribute.Property.QName,
                attribute.Value.InnerText),
        };
    }

    OpenXmlElement? GetRoot(OpenXmlElement element)
    {
        if (!this.parent.HasValue)
        {
            return element.GetPart()?.RootElement;
        }

        var parent = this.parent.Value;

        foreach (var ancestor in element.Ancestors())
        {
            if (ancestor.QName.Equals(parent))
            {
                return ancestor;
            }
        }

        return null;
    }

    class DuplicateFinder
    {
        readonly StringComparer comparer;

        bool isCompleted;
        HashSet<string?>? set;
        HashSet<string?>? duplicate;

        public DuplicateFinder(StringComparer comparer) => this.comparer = comparer;

        /// <summary>
        /// Add a text value and track whether it has been seen before or not.
        /// </summary>
        public void Add(string? text)
        {
            if (isCompleted)
            {
                throw new InvalidOperationException();
            }

            set ??= [with(comparer)];

            if (!set.Add(text))
            {
                duplicate ??= [with(comparer)];

                duplicate.Add(text);
            }
        }

        /// <summary>
        /// Clear the tracking set to free up space
        /// </summary>
        public void Complete()
        {
            isCompleted = true;
            set = null;
        }

        /// <summary>
        /// Checks if a duplicate was detected. Once a duplicate is checked, subsequent calls will result in <c>false</c> so we only raise the error once.
        /// </summary>
        public bool IsDuplicate(string? text)
        {
            if (duplicate is null)
            {
                return false;
            }

            return duplicate.Remove(text);
        }
    }
}
