// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// 1.2 Attribute value should follow specified regular expression
/// </summary>
class AttributeValuePatternConstraint : SemanticConstraint
{
    readonly OpenXmlQualifiedName attribute;
    readonly string pattern;

    // Found when a value is validated, because reading a document creates the constraint too
    Func<string, bool>? isMatch;

    public AttributeValuePatternConstraint(OpenXmlQualifiedName attribute, string pattern)
        : base(SemanticValidationLevel.Element)
    {
        Debug.Assert(!string.IsNullOrEmpty(pattern));

        this.attribute = attribute;
        this.pattern = pattern;
    }

    /// <summary>
    /// Gets whether the value matches as it does with <c>^</c> and <c>$</c> around the pattern. That <c>$</c> also
    /// accepts a line feed at the end.
    /// </summary>
    internal bool IsMatch(string value)
    {
        isMatch ??= SchemaPattern.Find(pattern);

        return isMatch(value) ||
               (value is [.., '\n'] && isMatch(value[..^1]));
    }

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
        if (attribute.Value?.InnerText is not { Length: > 0 } text)
        {
            return null;
        }

        if (IsMatch(text))
        {
            return null;
        }

        return new()
        {
            Id = "Sem_AttributeValueDataTypeDetailed",
            ErrorType = ValidationErrorType.Schema,
            Node = element,
            Description = SR.Format(
                ValidationResources.Sem_AttributeValueDataTypeDetailed,
                attribute.Property.QName,
                text,
                SR.Format(ValidationResources.Sch_PatternConstraintFailed, string.Concat("^", pattern, "$"))),
        };
    }
}
