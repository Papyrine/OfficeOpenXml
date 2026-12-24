// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.


namespace DocumentFormat.OpenXml.Wordprocessing
{
    public class TextDirectionTests
    {
        [Arguments("val", "lr", "btLr")]
        [Arguments("val", "tb", "lrTb")]
        [Arguments("val", "tbV", "lrTbV")]
        [Arguments("val", "lrV", "tbLrV")]
        [Arguments("val", "rl", "tbRl")]
        [Arguments("val", "rlV", "tbRlV")]
        [Test]
        public async Task TextDirectionTranslationTest(string localName, string value, string newValue)
        {
            var element = new TextDirection();
            var xml = $"<w:tab xmlns:w=\"{element.NamespaceUri}\" w:{localName}=\"{value}\" />";

            element.OuterXml = xml;

            await Assert.That(element.HasAttributes).IsTrue();
            var attribute = await Assert.That(element.GetAttributes()).HasSingleItem();

            await Assert.That(attribute.LocalName).IsEqualTo(localName);
            await Assert.That(attribute.Value).IsEqualTo(newValue);
        }
    }
}
