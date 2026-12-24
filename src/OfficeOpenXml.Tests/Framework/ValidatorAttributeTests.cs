// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.Xml;
using DocumentFormat.OpenXml.Framework.Metadata;

namespace DocumentFormat.OpenXml.Framework.Tests
{
    public class ValidatorAttributeTests
    {
        [Test]
        public async Task NoValidators()
        {
            var provider = new ElementMetadataFactoryFeature();
            var attributes = provider.GetMetadata(new NoValidatorsElement());
            var attribute = await Assert.That(attributes.Attributes).HasSingleItem();

            var single = await Assert.That(attribute.Validators).HasSingleItem();

            await Assert.That(single).IsTypeOf<StringValidator>();
        }

        [Test]
        public async Task RequiredValidation()
        {
            var provider = new ElementMetadataFactoryFeature();
            var attributes = provider.GetMetadata(new ContainsRequiredValidator());
            var attribute = await Assert.That(attributes.Attributes).HasSingleItem();

            var errors = attribute.Validators.ToList();
            await Assert.That(errors).Count().IsEqualTo(2);
            await Assert.That(errors[0]).IsTypeOf<RequiredValidator>();
            await Assert.That(errors[1]).IsTypeOf<StringValidator>();
        }

        [Test]
        public async Task JustUnion()
        {
            var provider = new ElementMetadataFactoryFeature();
            var attributes = provider.GetMetadata(new JustUnionValidator());
            var attribute = await Assert.That(attributes.Attributes).HasSingleItem();

            var errors = attribute.Validators.ToList();
            await Assert.That(errors).Count().IsEqualTo(2);
            var union = (await Assert.That(errors[0]).IsTypeOf<UnionValidator>())!;
            var errors2 = union.Validators.ToList();
            await Assert.That(errors2).Count().IsEqualTo(2);
            await Assert.That(errors2[0]).IsTypeOf<StringValidator>();
            await Assert.That(errors2[1]).IsTypeOf<StringValidator>();
            await Assert.That(errors[1]).IsTypeOf<StringValidator>();
        }

        private class NoValidatorsElement : BaseElement
        {
            public StringValue? Val { get; set; }

            internal override void ConfigureMetadata(ElementMetadata.Builder builder) => builder.AddElement<NoValidatorsElement>()
                .AddAttribute("val", a => a.Val);
        }

        private class ContainsRequiredValidator : BaseElement
        {
            public StringValue? Val { get; set; }

            internal override void ConfigureMetadata(ElementMetadata.Builder builder) => builder.AddElement<NoValidatorsElement>()
                .AddAttribute("val", a => a.Val, a =>
                {
                    a.AddValidator(new RequiredValidator());
                });
        }

        private class JustUnionValidator : BaseElement
        {
            public StringValue? Val { get; set; }

            internal override void ConfigureMetadata(ElementMetadata.Builder builder) => builder.AddElement<NoValidatorsElement>()
                .AddAttribute("val", a => a.Val, a =>
                {
                    a.AddUnion(aa =>
                    {
                        aa.AddValidator(new StringValidator { IsId = true });
                        aa.AddValidator(new StringValidator { IsNcName = true });
                    });
                });
        }

        private class BaseElement : OpenXmlElement
        {
            public override bool HasChildren => throw new NotImplementedException();

            public override void RemoveAllChildren() => throw new NotImplementedException();

            internal override void WriteContentTo(XmlWriter w) => throw new NotImplementedException();

            private protected override void Populate(XmlReader xmlReader, OpenXmlLoadMode loadMode) => throw new NotImplementedException();
        }
    }
}
