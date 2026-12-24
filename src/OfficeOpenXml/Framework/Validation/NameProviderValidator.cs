// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml;

class NameProviderValidator : IValidator, INameProvider
{
    readonly IValidator other;

    public NameProviderValidator(IValidator other, XmlQualifiedName qname)
    {
        this.other = other;
        QName = qname;
    }

    public XmlQualifiedName QName { get; }

    public void Validate(ValidationContext context) => other.Validate(context);
}
