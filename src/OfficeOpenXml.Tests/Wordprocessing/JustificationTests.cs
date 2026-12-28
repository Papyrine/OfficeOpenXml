// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Wordprocessing;

public class JustificationTests
{
    const string strictNamespace = "http://purl.oclc.org/ooxml/wordprocessingml/main";

    [Arguments("val", "start", "left")]
    [Arguments("val", "end", "right")]
    [Arguments("val", "other", "other")]
    [Test]
    public async Task JustificationAttributeTranslationTest(string localName, string value, string newValue)
    {
        var element = new Justification();
        var xml = $"""<w:tab xmlns:w="{strictNamespace}" w:{localName}="{value}" />""";

        element.OuterXml = xml;

        await Assert.That(element.HasAttributes).IsTrue();
        var attribute = await Assert.That(element.GetAttributes()).HasSingleItem();

        await Assert.That(attribute.LocalName).IsEqualTo(localName);
        await Assert.That(attribute.Value).IsEqualTo(newValue);
    }
}
