// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;

class ValidatorBuilder
{
    readonly List<IValidator> validators = [];

    public void AddValidator(IValidator validator)
    {
        if (validator is RequiredValidator)
        {
            validators.Insert(0, validator);
        }
        else
        {
            validators.Add(validator);
        }
    }

    public void AddValidator<TSimpleType>(IValidator validator)
        where TSimpleType : OpenXmlSimpleType, new()
    {
        var wrapped = new SimpleTypeValidator<TSimpleType>(validator);

        // If the original validator provided a qname, we need to ensure the wrapped one does too
        if (validator is INameProvider name)
        {
            var qname = name.QName ?? typeof(TSimpleType).GetSimpleTypeQualifiedName();
            validators.Add(new NameProviderValidator(wrapped, qname));
        }
        else
        {
            validators.Add(wrapped);
        }
    }

    public void InsertValidator(int index, IValidator validator) => validators.Insert(index, validator);

    protected IValidator[] GetValidators() => validators?.ToArray() ?? [];
}
