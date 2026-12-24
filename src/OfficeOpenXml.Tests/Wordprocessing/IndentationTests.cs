// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.


namespace DocumentFormat.OpenXml.Wordprocessing
{
    public class IndentationTests
    {
        [Arguments("left", "something", "start")]
        [Arguments("left", "other", "start")]
        [Arguments("leftChars", "something", "startChars")]
        [Arguments("leftChars", "other", "startChars")]
        [Arguments("right", "something", "end")]
        [Arguments("right", "other", "end")]
        [Arguments("rightChars", "something", "endChars")]
        [Arguments("rightChars", "other", "endChars")]
        [Test]
        public async Task IndendationAttributeTranslationTest(string localName, string value, string newLocalName)
        {
            var element = new Indentation();
            var xml = $"<w:ind xmlns:w=\"{element.NamespaceUri}\" w:{localName}=\"{value}\" />";

            element.OuterXml = xml;

            await Assert.That(element.HasAttributes).IsTrue();
            var attribute = await Assert.That(element.GetAttributes()).HasSingleItem();

            await Assert.That(attribute.LocalName).IsEqualTo(newLocalName);
            await Assert.That(attribute.Value).IsEqualTo(value);
        }
    }
}
