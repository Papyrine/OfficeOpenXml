// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.


namespace DocumentFormat.OpenXml.Wordprocessing
{
    public class DocumentTests
    {
        [Arguments("conformance", "strict", true)]
        [Arguments("conformance", "anything", false)]
        [Arguments("conformance", "", false)]
        [Arguments("anything", "something", false)]
        [Test]
        public async Task DocumentAttributeTranslationTest(string localName, string value, bool remove)
        {
            var doc = new Document();
            var xml = $"<w:document xmlns:w=\"{doc.NamespaceUri}\" {localName}=\"{value}\" />";

            doc.OuterXml = xml;

            if (remove)
            {
                await Assert.That(doc.HasAttributes).IsFalse();
                await Assert.That(doc.GetAttributes()).IsEmpty();
            }
            else
            {
                await Assert.That(doc.HasAttributes).IsTrue();
                var attribute = await Assert.That(doc.GetAttributes()).HasSingleItem();

                await Assert.That(attribute.LocalName).IsEqualTo(localName);
                await Assert.That(attribute.Value).IsEqualTo(value);
            }
        }
    }
}
