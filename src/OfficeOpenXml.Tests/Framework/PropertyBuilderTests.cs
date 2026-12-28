// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#pragma warning disable CA1812

public class PropertyBuilderTests
{
    [Test]
    public async Task Sanity()
    {
        var builder = new ElementMetadata.Builder(new OpenXmlNamespaceResolver());
        builder.AddAttribute<StringValue>("s", nameof(SomeElement.Str), _ =>
        {
        });
        var data = builder.Build();

        var element = new ElementMetadataState(data);

        await Assert.That(element.Attributes.GetProperty(nameof(SomeElement.Str)).Value).IsNull();

        var value = new StringValue();

        element.Attributes.GetProperty(nameof(SomeElement.Str)).Value = value;

        await Assert.That(element.Attributes.GetProperty(nameof(SomeElement.Str)).Value).IsSameReferenceAs(value);
    }

    [Test]
    public async Task IsRequired()
    {
        var builder = new ElementMetadata.Builder(new OpenXmlNamespaceResolver());
        builder.AddAttribute<StringValue>("s", nameof(SomeElement.Str), a =>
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

    [Test]
    public async Task OneValidator()
    {
        var builder = new ElementMetadata.Builder(new OpenXmlNamespaceResolver());
        var validator = new RequiredValidator();
        builder.AddAttribute<StringValue>("s", nameof(SomeElement.Str), validator);
        var data = builder.Build();

        var attribute = await Assert.That(data.Attributes).HasSingleItem();

        await Assert.That(attribute!.PropertyName).IsEqualTo("Str");
        await Assert.That(attribute.QName.Name).IsEqualTo("s");

        var validators = attribute.Validators.ToList();
        await Assert.That(validators).Count().IsEqualTo(2);
        await Assert.That(validators[0]).IsSameReferenceAs(validator);
        await Assert.That(validators[1]).IsTypeOf<StringValidator>();
    }

    class SomeElement : OpenXmlElement
    {
        public StringValue? Str { get; set; }

        public override bool HasChildren => throw new NotImplementedException();

        public override void RemoveAllChildren() => throw new NotImplementedException();

        internal override void WriteContentTo(XmlWriter w) => throw new NotImplementedException();

        private protected override void Populate(XmlReader xmlReader, OpenXmlLoadMode loadMode, OpenXmlElementContext? context) => throw new NotImplementedException();
    }
}
