// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Packaging;
using NSubstitute;

namespace DocumentFormat.OpenXml.Tests;

public class UnknownElementTests
{
    /// <summary>
    /// A test for the OpenXmlUnknownElement.CreateOpenXmlUnknownElement with an outer xml.
    /// </summary>
    [Test]
    public async Task CreateOpenXmlUnknownElmenentTest()
    {
        var container = GetContainer();

        // Valid outer xml
        var validOuterXml = "<myElement  xmlns=\"http://schemas.microsoft.com/office/2006/01/customui\"></myElement>";
        var unknown1 = container.CreateUnknownElement(validOuterXml);
        await Assert.That(unknown1.OuterXml).IsEqualTo(validOuterXml);

        // Valid outer xml but starting with whitespace.
        var validOuterXmlWithWhitespaces = "   <myElement  xmlns=\"http://schemas.microsoft.com/office/2006/01/customui\"></myElement>";
        var unknown2 = container.CreateUnknownElement(validOuterXmlWithWhitespaces);
        await Assert.That(unknown2.OuterXml).IsEqualTo(validOuterXmlWithWhitespaces);

        // Check bug #484153.
        var outerXmlWithXmlDecl = "<?xml version=\"1.0\" encoding=\"utf-8\"?><customUI  xmlns=\"http://schemas.microsoft.com/office/2006/01/customui\"></customUI>";
        var ex1 = Assert.ThrowsExactly<ArgumentException>(() => container.CreateUnknownElement(outerXmlWithXmlDecl));
        await Assert.That(ex1.Message).StartsWith(ExceptionMessages.InvalidOuterXml);
    }

    [Test]
    public async Task Create2()
    {
        var paragraphOuterXml = "<w:p w:rsidP=\"001\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:r><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r></w:p>";
        var paragraphInnerXml = "<w:r xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:t>Run Text.</w:t><w:t>Run 2.</w:t></w:r>";

        var unknownElement = GetContainer().CreateUnknownElement(paragraphOuterXml);
        await Assert.That(unknownElement.OuterXml).IsEqualTo(paragraphOuterXml);
        await Assert.That(unknownElement.InnerXml).IsEqualTo(paragraphInnerXml);
    }

    [Test]
    public async Task TwiceCallsToLoadAttributeOnUnknown()
    {
        var container = GetContainer();

        var rawxml = @"<dgm14:cNvPr xmlns:dgm14=""http://schemas.microsoft.com/officeart/2007/7/20/diagram"" id=""0"" name="""" />";
        var ele = container.CreateUnknownElement(rawxml);

        await Assert.That(ele.GetAttributes().Count).IsEqualTo(2);
        await Assert.That(ele.OuterXml).IsEqualTo(rawxml);

        var clone = ele.Clone() as OpenXmlUnknownElement;
        await Assert.That(clone.GetAttributes().Count).IsEqualTo(2);
        await Assert.That(clone.OuterXml).IsEqualTo(rawxml);
    }

    /// <summary>
    /// Test the Clone on OpenXmlUnknownElement.
    /// </summary>
    [Test]
    public async Task CloneUnknownElementTest()
    {
        var outerXml = "<a:txBody xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:p><a:r><a:t>Text in &lt;drawing&gt;.</a:t></a:r></a:p></a:txBody>";

        var container = GetContainer();

        var unknownElement = container.CreateUnknownElement(outerXml);

        await Assert.That(unknownElement.FirstChild).IsTypeOf<OpenXmlUnknownElement>();
        await Assert.That(unknownElement.FirstChild.FirstChild).IsTypeOf<OpenXmlUnknownElement>();
        await Assert.That(unknownElement.FirstChild.FirstChild.FirstChild).IsTypeOf<OpenXmlUnknownElement>();
        await Assert.That((unknownElement.FirstChild.FirstChild.FirstChild as OpenXmlUnknownElement).Text).IsEqualTo("Text in <drawing>.");

        await Assert.That(unknownElement.OuterXml).IsEqualTo(outerXml);

        var clonedElement = unknownElement.CloneNode(true);

        await Assert.That(clonedElement.LocalName).IsEqualTo("txBody");
        await Assert.That(clonedElement.Prefix).IsEqualTo("a");
        await Assert.That(clonedElement.NamespaceUri).IsEqualTo("http://schemas.openxmlformats.org/drawingml/2006/main");
        await Assert.That(clonedElement).IsTypeOf<OpenXmlUnknownElement>();

        await Assert.That(clonedElement.FirstChild).IsTypeOf<OpenXmlUnknownElement>();
        await Assert.That(clonedElement.FirstChild.FirstChild).IsTypeOf<OpenXmlUnknownElement>();
        await Assert.That(clonedElement.FirstChild.FirstChild.FirstChild).IsTypeOf<OpenXmlUnknownElement>();
        await Assert.That((clonedElement.FirstChild.FirstChild.FirstChild as OpenXmlUnknownElement).Text).IsEqualTo("Text in <drawing>.");

        await Assert.That(clonedElement.OuterXml).IsEqualTo(outerXml);

        clonedElement = unknownElement.CloneNode(false);

        await Assert.That(clonedElement.LocalName).IsEqualTo("txBody");
        await Assert.That(clonedElement.Prefix).IsEqualTo("a");
        await Assert.That(clonedElement.NamespaceUri).IsEqualTo("http://schemas.openxmlformats.org/drawingml/2006/main");
        await Assert.That(clonedElement.FirstChild).IsNull();
    }

    private OpenXmlPartContainer GetContainer()
    {
        var container = Substitute.ForPartsOf<OpenXmlPartContainer>();

        var namespaceResolver = Substitute.For<IOpenXmlNamespaceResolver>();
        container.Features.Set(namespaceResolver);

        return container;
    }
}
