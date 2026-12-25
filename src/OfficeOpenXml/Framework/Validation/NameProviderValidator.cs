// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class NameProviderValidator(IValidator other, XmlQualifiedName qname) : IValidator, INameProvider
{
    public XmlQualifiedName QName { get; } = qname;

    public void Validate(ValidationContext context) => other.Validate(context);
}
