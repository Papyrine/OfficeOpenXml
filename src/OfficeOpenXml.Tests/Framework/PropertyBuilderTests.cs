// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.Xml;
using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Framework.Metadata;

#pragma warning disable CA1812

namespace DocumentFormat.OpenXml.Framework.Tests
{
    public class PropertyBuilderTests
    {
        [Test]
        public async Task Sanity()
        {
            var builder = new ElementMetadata.Builder(new OpenXmlNamespaceResolver());
            builder.AddElement<SomeElement>()
                .AddAttribute("s", a => a.Str, a =>
                {
                });
            var data = builder.Build();

            var element = new Metadata.ElementState(data);

            await Assert.That(element.Attributes.GetProperty(nameof(SomeElement.Str)).Value).IsNull();

            var value = new StringValue();

            element.Attributes.GetProperty(nameof(SomeElement.Str)).Value = value;

            await Assert.That(element.Attributes.GetProperty(nameof(SomeElement.Str)).Value).IsSameReferenceAs(value);
        }

        [Test]
        public async Task IsRequired()
        {
            var builder = new ElementMetadata.Builder(new OpenXmlNamespaceResolver());
            builder.AddElement<SomeElement>()
                .AddAttribute("s", a => a.Str, a =>
                {
                    a.AddValidator(new RequiredValidator());
                });
            var data = builder.Build();

            var elementData = await Assert.That(data.Attributes).HasSingleItem();

            var errors = elementData.Validators.ToList();
            await Assert.That(errors).Count().IsEqualTo(2);
            await Assert.That(errors[0]).IsTypeOf<RequiredValidator>();
            await Assert.That(errors[1]).IsTypeOf<StringValidator>();
        }

        private class SomeElement : OpenXmlElement
        {
            public StringValue? Str { get; set; }

            public override bool HasChildren => throw new NotImplementedException();

            public override void RemoveAllChildren() => throw new NotImplementedException();

            internal override void WriteContentTo(XmlWriter w) => throw new NotImplementedException();

            private protected override void Populate(XmlReader xmlReader, OpenXmlLoadMode loadMode) => throw new NotImplementedException();
        }
    }
}
