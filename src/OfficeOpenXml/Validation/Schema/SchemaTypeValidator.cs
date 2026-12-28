// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// Validate an OpenXmlElement based on the schema.
/// </summary>
class SchemaTypeValidator
{
    /// <summary>
    /// Only validation whether the children elements are valid according to this type's constraint defined in schema.
    /// </summary>
    /// <param name="validationContext">The validation context.</param>
    public static void Validate(ValidationContext validationContext)
    {
        var theElement = validationContext.Stack.Current?.Element;

        if (theElement is null)
        {
            return;
        }

        Debug.Assert(theElement is not OpenXmlUnknownElement);
        Debug.Assert(theElement is not OpenXmlMiscNode);

        if (theElement.IsReservedElement())
        {
            // MiscElement, UnknownElement,
            // AlternateContent, AlternateContentChoice, AlternateContentFallback
            if (theElement.IsAlternateContent())
            {
                AlternateContentValidator.Validate(validationContext);
            }

            Debug.Assert(theElement is not AlternateContentChoice);
            Debug.Assert(theElement is not AlternateContentFallback);

            return;
        }

        // validate Ignorable, ProcessContent, etc. compatibility-rule attributes
        CompatibilityRuleAttributesValidator.ValidateMcAttributes(validationContext);

        if (theElement is IValidator validator)
        {
            validator.Validate(validationContext);
        }

        ValidateAttributes(validationContext);

        // validate particles
        if (theElement is OpenXmlLeafTextElement)
        {
            ValidateSimpleContextComplexType(validationContext);
        }
        else if (theElement is OpenXmlLeafElement)
        {
            ValidateEmptyComplexType(validationContext);
        }
        else
        {
            Debug.Assert(theElement is OpenXmlCompositeElement);

            Debug.Assert(theElement is not AlternateContentChoice);
            Debug.Assert(theElement is not AlternateContentFallback);

            if (theElement.Metadata.Particle is not null)
            {
                // composite element
                ValidateCompositeComplexType(validationContext);
            }
            else
            {
                // special case, see O14 bug #662644
                // A root element which does not allow any children.
                Debug.Assert(theElement is OpenXmlPartRootElement);
                ValidateEmptyRootComplexType(validationContext);
            }
        }
    }

    /// <summary>
    /// Validate the attributes constraint.
    /// </summary>
    /// <param name="validationContext">The validation context.</param>
    static void ValidateAttributes(ValidationContext validationContext)
    {
        var element = validationContext.Stack.Current?.Element;

        if (element is null)
        {
            return;
        }

        foreach (var attribute in element.ParsedState.Attributes)
        {
            var validators = attribute.Property.Validators;

            // Most attributes of most elements aren't set
            if (attribute.HasValue || CheckMissingValue(validators))
            {
                ValidateValue(validationContext, validators, attribute.Value, attribute.Property, true);
            }
        }

        // all unknown attributes (attributes not defined in schema) are in ExtendedAttributes.
        // they should be errors
        foreach (var extendedAttribute in element.ExtendedAttributes)
        {
            if (validationContext.McContext.IsIgnorableNs(extendedAttribute.QName.Namespace))
            {
                // Ignorable attribute, no error.
            }

            // xml:space is always allowed
            else if (extendedAttribute.NamespaceUri == "http://www.w3.org/XML/1998/namespace")
            {
            }
            else
            {
                // emit error
                validationContext.AddError(validationContext.ComposeSchemaValidationError(element, null, "Sch_UndeclaredAttribute", extendedAttribute.XmlQualifiedName.ToString()));
            }
        }
    }

    /// <summary>
    /// Gets whether one of the validators can find an error when there is no value. These ones never do.
    /// </summary>
    static bool CheckMissingValue(ReadOnlyArray<IValidator> validators)
    {
        foreach (var validator in validators)
        {
            if (validator is not (StringValidator or NumberValidator or EnumValidator or ListValidator or OfficeVersionValidator))
            {
                return true;
            }
        }

        return false;
    }

    static void ValidateValue(ValidationContext validationContext, ReadOnlyArray<IValidator> validators, OpenXmlSimpleType? value, AttributeMetadata state, bool isAttribute)
    {
        var errors = validationContext.Errors.Count;

        using (validationContext.Stack.Push(value, state, isAttribute))
        {
            foreach (var validator in validators)
            {
                validator.Validate(validationContext);

                // Break early if validation has hit an error
                if (errors != validationContext.Errors.Count)
                {
                    return;
                }
            }
        }
    }

    /// <summary>
    /// empty CT, OpenXmlLeafElement
    /// </summary>
    static void ValidateEmptyComplexType(ValidationContext validationContext)
    {
        if (validationContext.Stack.Current?.Element is not OpenXmlLeafElement leafElement)
        {
            return;
        }

        if (leafElement.ShadowElement is not null)
        {
            foreach (var child in leafElement.ShadowElement.ChildElements)
            {
                if (child is not OpenXmlMiscNode)
                {
                    var errorInfo = validationContext.ComposeSchemaValidationError(leafElement, null, "Sch_InvalidChildinLeafElement", leafElement.XmlQualifiedName.ToString());
                    validationContext.AddError(errorInfo);
                    return; // just return one error is enough.
                }
            }
        }
    }

    /// <summary>
    /// empty CT, but used as part root element, OpenXmlPartRootElement
    /// </summary>
    static void ValidateEmptyRootComplexType(ValidationContext validationContext)
    {
        if (validationContext.Stack.Current?.Element is not OpenXmlCompositeElement element)
        {
            return;
        }

        foreach (var child in element.ChildElements)
        {
            if (child is not OpenXmlMiscNode)
            {
                var errorInfo = validationContext.ComposeSchemaValidationError(element, null, "Sch_InvalidChildinLeafElement", element.XmlQualifiedName.ToString());
                validationContext.AddError(errorInfo);
                return; // just return one error is enough.
            }
        }
    }

    /// <summary>
    /// simple content CT, OpenXmlLeafTextElement
    /// </summary>
    static void ValidateSimpleContextComplexType(ValidationContext validationContext)
    {
        // first check whether there are invalid children under this OpenXmlLeafTextElement.
        ValidateEmptyComplexType(validationContext);

        if (validationContext.Stack.Current?.Element is not OpenXmlLeafTextElement element)
        {
            return;
        }

        var state = new LeafAccessor(element);

        ValidateValue(validationContext, element.ParsedState.Metadata.Validators, state.Value, state, false);
    }

    /// <summary>
    /// Composite CT
    /// </summary>
    static void ValidateCompositeComplexType(ValidationContext validationContext)
    {
        var particleConstraint = validationContext.GetParticleConstraint();

        if (particleConstraint is null)
        {
            return;
        }

        switch (particleConstraint.ParticleType)
        {
            case ParticleType.All:
            case ParticleType.Choice:
            case ParticleType.Sequence:
            case ParticleType.Group:
                var particleValidator = (ParticleValidator?)particleConstraint.ParticleValidator;
                particleValidator?.Validate(validationContext);
                break;

            default:
                Debug.Assert(false);
                break;
        }
    }

    [DebuggerDisplay("{PropertyName,nq}")]
    class LeafAccessor(OpenXmlLeafTextElement element) : AttributeMetadata
    {
        public OpenXmlSimpleType Value { get; } = element.InnerTextToValue(element.Text);

        public override string PropertyName => "Value";

        public override OpenXmlQualifiedName QName => element.QName;

        public override ReadOnlyArray<IValidator> Validators => element.ParsedState.Metadata.Validators;

        public override Type Type => Value.GetType();

        public override OpenXmlSimpleType CreateNew() => throw new NotImplementedException();
    }
}
