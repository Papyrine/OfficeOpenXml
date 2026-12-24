// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Validation;

#pragma warning disable CA1001 // Types that own disposable fields should be disposable

class ValidationStack
{
    readonly ValidationContextDisposable popDisposable;
    readonly Stack<ValidationElement> elements;
    readonly Stack<ValidationElement> available;

    public ValidationStack()
    {
        // Start off with a depth of 5
        elements = new(5);
        available = new(5);
        popDisposable = new(this);
    }

    public ValidationElement? Current => elements.Count > 0 ? elements.Peek() : default;

    public IDisposable Push(OpenXmlPackage? package = null, OpenXmlPart? part = null, OpenXmlElement? element = null)
    {
        var current = Current;
        var updated = GetOrCreateElement();

        updated.CopyFrom(current);

        updated.Package = package ?? current?.Package;
        updated.Part = part ?? current?.Part;
        updated.Element = element ?? current?.Element;

        elements.Push(updated);

        return popDisposable;
    }

    public IDisposable Push(OpenXmlSimpleType value)
    {
        var current = Current;
        var element = GetOrCreateElement();

        element.CopyFrom(current);

        element.Value = value;

        elements.Push(element);

        return popDisposable;
    }

    public IDisposable Push(OpenXmlSimpleType? value, AttributeMetadata property, bool isAttribute)
    {
        var current = Current;
        var element = GetOrCreateElement();

        element.CopyFrom(current);

        element.Value = value;
        element.Property = property;
        element.IsAttribute = isAttribute;

        elements.Push(element);

        return popDisposable;
    }

    public IDisposable Push(Action<ValidationErrorInfo> addError)
    {
        var current = Current;
        var element = GetOrCreateElement();

        element.CopyFrom(current);

        element.AddError = addError;

        elements.Push(element);

        return popDisposable;
    }

    ValidationElement GetOrCreateElement()
    {
        if (available.Count > 0)
        {
            return available.Pop();
        }

        return new();
    }

    sealed class ValidationContextDisposable : IDisposable
    {
        readonly ValidationStack stack;

        public ValidationContextDisposable(ValidationStack stack) => this.stack = stack;

        public void Dispose()
        {
            var available = stack.elements.Pop();

            available.Clear();

            stack.available.Push(available);
        }
    }
}
