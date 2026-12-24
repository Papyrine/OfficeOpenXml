// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Validation;

class UnionValidator : IValidator
{
    readonly ReadOnlyArray<IValidator> others;

    public UnionValidator(ReadOnlyArray<IValidator> others, byte id)
    {
        this.others = others;
        Id = id;
    }

    public byte Id { get; }

    public IEnumerable<IValidator> Validators => others;

    public void Validate(ValidationContext context)
    {
        var current = context.Stack.Current;

        if (current?.Property is null)
        {
            return;
        }

        var errorRaised = false;

        using (context.Stack.Push(_ => errorRaised = true))
        {
            foreach (var other in others)
            {
                other.Validate(context);

                if (!errorRaised)
                {
                    return;
                }

                errorRaised = false;
            }
        }

        context.CreateError(
            id: "Sch_AttributeUnionFailedEx",
            description: SR.Format(ValidationResources.Sch_AttributeUnionFailedEx, current.Property.QName, current.Value),
            errorType: ValidationErrorType.Schema);
    }
}
