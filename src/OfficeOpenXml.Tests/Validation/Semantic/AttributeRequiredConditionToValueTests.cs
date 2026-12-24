// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using DocumentFormat.OpenXml.Framework.Metadata;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Validation.Semantic;

namespace DocumentFormat.OpenXml.Tests.Validation.Semantic
{
    public class AttributeRequiredConditionToValueTests
    {
        private const string RequiredValue = "requiredValue";
        private const string ExpectedConditionValue = "hello";
        private const string UnexpectedConditionValue = "helloWorld!";

        [Test]
        [Arguments(null, null)]
        [Arguments(null, UnexpectedConditionValue)]
        [Arguments(RequiredValue, UnexpectedConditionValue)]
        [Arguments(RequiredValue, null)]
        [Arguments(RequiredValue, ExpectedConditionValue)]
        public async Task NoErrors(string required, string condition)
        {
            var validator = new OpenXmlValidator();
            var element = new TestElement();

            if (required is string)
            {
                element.Required = required;
            }

            if (condition is string)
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
                Condition = ExpectedConditionValue,
            };

            var error = await Assert.That(validator.Validate(element)).HasSingleItem();

            await Assert.That(error.Id).IsEqualTo("Sem_AttributeRequiredConditionToValue");
            await Assert.That(error.ErrorType).IsEqualTo(ValidationErrorType.Semantic);
        }

        private class TestElement : OpenXmlCompositeElement
        {
            public StringValue Required
            {
                get => GetAttribute<StringValue>();
                set => SetAttribute(value);
            }

            public StringValue Condition
            {
                get => GetAttribute<StringValue>();
                set => SetAttribute(value);
            }

            internal override void ConfigureMetadata(ElementMetadata.Builder builder)
            {
                builder.AddElement<TestElement>()
                    .AddAttribute(":required", t => t.Required)
                    .AddAttribute(":condition", t => t.Condition);

                builder.AddConstraint(new AttributeRequiredConditionToValue(builder.CreateQName(":required"), builder.CreateQName(":condition"), ExpectedConditionValue));
            }
        }
    }
}
