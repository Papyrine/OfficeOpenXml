// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Tests.Validation.Semantic;

public class AttributeRequiredConditionToValueTests
{
    const string requiredValue = "requiredValue";
    const string expectedConditionValue = "hello";
    const string unexpectedConditionValue = "helloWorld!";

    [Test]
    [Arguments(null, null)]
    [Arguments(null, unexpectedConditionValue)]
    [Arguments(requiredValue, unexpectedConditionValue)]
    [Arguments(requiredValue, null)]
    [Arguments(requiredValue, expectedConditionValue)]
    public async Task NoErrors(string? required, string? condition)
    {
        var validator = new OpenXmlValidator();
        var element = new TestElement();

        if (required is not null)
        {
            element.Required = required;
        }

        if (condition is not null)
        {
            element.Condition = condition;
        }

        var results = validator.Validate(element);

        await Assert.That(results).IsEmpty();
    }

    [Test]
    public async Task SemanticErrorValue()
    {
        var validator = new OpenXmlValidator();
        var element = new TestElement
        {
            Condition = expectedConditionValue,
        };

        var error = await Assert.That(validator.Validate(element)).HasSingleItem();

        await Assert.That(error.Id).IsEqualTo("Sem_AttributeRequiredConditionToValue");
        await Assert.That(error.ErrorType).IsEqualTo(ValidationErrorType.Semantic);
    }

    class TestElement : OpenXmlCompositeElement
    {
        public StringValue? Required
        {
            get => GetAttribute<StringValue>();
            set => SetAttribute(value);
        }

        public StringValue? Condition
        {
            get => GetAttribute<StringValue>();
            set => SetAttribute(value);
        }

        internal override void ConfigureMetadata(ElementMetadata.Builder builder)
        {
            builder.AddElement<TestElement>()
                .AddAttribute(":required", _ => _.Required)
                .AddAttribute(":condition", _ => _.Condition);

            builder.AddConstraint(new AttributeRequiredConditionToValue(builder.CreateQName(":required"), builder.CreateQName(":condition"), expectedConditionValue));
        }
    }
}
