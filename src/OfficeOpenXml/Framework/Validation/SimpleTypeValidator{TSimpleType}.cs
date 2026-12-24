// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Diagnostics.CodeAnalysis;
using OfficeOpenXml;

class SimpleTypeValidator<TSimpleType> : IValidator
    where TSimpleType : OpenXmlSimpleType, new()
{
    readonly IValidator other;

    public SimpleTypeValidator(IValidator other) => this.other = other;

    public void Validate(ValidationContext context)
    {
        if (context.Stack.Current is not ValidationElement current)
        {
            return;
        }

        if (TryTransformValue(current, out var updated))
        {
            using (context.Stack.Push(updated))
            {
                other.Validate(context);
            }
        }
        else
        {
            other.Validate(context);
        }
    }

    static bool TryTransformValue(in ValidationElement current, [MaybeNullWhen(false)] out OpenXmlSimpleType type)
    {
        var input = current.Value;

        if (input is null)
        {
            type = null;
            return false;
        }

        if (input is TSimpleType)
        {
            type = null;
            return false;
        }

        type = new TSimpleType
        {
            InnerText = input.InnerText,
        };

        return true;
    }
}
