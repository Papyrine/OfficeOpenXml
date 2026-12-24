// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.


namespace DocumentFormat.OpenXml.Wordprocessing
{
    public class StylePaneSortMethodsTests
    {
        [Arguments("val", "name", "0000")]
        [Arguments("val", "priority", "0001")]
        [Arguments("val", "default", "0002")]
        [Arguments("val", "font", "0003")]
        [Arguments("val", "basedOn", "0004")]
        [Arguments("val", "type", "0005")]
        [Test]
        public async Task StylePaneSortMethodAttributeTranslationXmlTests(string localName, string value, string newValue)
        {
            var element = new StylePaneSortMethods();
            var xml = $"<w:tab xmlns:w=\"{element.NamespaceUri}\" w:{localName}=\"{value}\" />";
            element.OuterXml = xml;

            await Assert.That(element.HasAttributes).IsTrue();
            var attribute = await Assert.That(element.GetAttributes()).HasSingleItem();

            await Assert.That(attribute.LocalName).IsEqualTo(localName);
            await Assert.That(attribute.Value).IsEqualTo(newValue);

            await Assert.That(element.HasAttributes).IsTrue();
            var attribute2 = await Assert.That(element.GetAttributes()).HasSingleItem();

            await Assert.That(attribute2.LocalName).IsEqualTo(localName);
            await Assert.That(attribute2.Value).IsEqualTo(newValue);
        }
    }
}
