// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

static class SchemaValidation
{
    /// <summary>
    /// Validate the DOM tree under the specified OpenXmlElement.
    /// </summary>
    /// <param name="openXmlElement">The root of the sub tree.</param>
    /// <returns>Returns the validation result in ValidationResult.</returns>
    /// <remarks>
    /// Only schema validating.
    /// </remarks>
    public static List<ValidationErrorInfo> Validate(OpenXmlElement openXmlElement)
    {
        Debug.Assert(openXmlElement is not (OpenXmlUnknownElement or OpenXmlMiscNode));

        // Can not just validate AlternateContent / Choice / Fallback
        Debug.Assert(openXmlElement is not (AlternateContentChoice or AlternateContentFallback));

        var validationContext = new ValidationContext(new OpenXmlNamespaceResolver());

        validationContext.Stack.Push(element: openXmlElement);

        DocumentValidator.Validate(validationContext);

        return validationContext.Errors;
    }
}
