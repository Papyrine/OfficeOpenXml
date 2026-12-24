// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.IO;
using System.Xml;
using DocumentFormat.OpenXml.Features;

namespace DocumentFormat.OpenXml.Wordprocessing
{
    public class TableLookTests
    {
        [Arguments("firstRow", "true", 0x0020)]
        [Arguments("firstRow", "1", 0x020)]
        [Arguments("firstRow", "false", 0x020)]
        [Arguments("lastRow", "true", 0x040)]
        [Arguments("lastRow", "1", 0x040)]
        [Arguments("lastRow", "false", 0x040)]
        [Arguments("firstColumn", "true", 0x080)]
        [Arguments("firstColumn", "1", 0x080)]
        [Arguments("firstColumn", "false", 0x080)]
        [Arguments("lastColumn", "true", 0x100)]
        [Arguments("lastColumn", "1", 0x100)]
        [Arguments("lastColumn", "false", 0x100)]
        [Arguments("noHBand", "true", 0x200)]
        [Arguments("noHBand", "1", 0x200)]
        [Arguments("noHBand", "false", 0x200)]
        [Arguments("noVBand", "true", 0x400)]
        [Arguments("noVBand", "1", 0x400)]
        [Arguments("noVBand", "false", 0x400)]
        [Test]
        public async Task TableLookTranslationTests(string localName, string value, int newValue)
        {
            const int Padding = 4;
            const int Base = 16;

            var valueIsTrue = value == "true" || value == "1";
            var element = new TableLook();
            var xml = $"<w:{element.LocalName} xmlns:w=\"{element.NamespaceUri}\" w:{localName}=\"{value}\" />";

            element.OuterXml = xml;

            await Assert.That(element.HasAttributes).IsTrue();
            var attribute = await Assert.That(element.GetAttributes()).HasSingleItem();
            var expected = Convert.ToString(valueIsTrue ? newValue : 0, Base).PadLeft(Padding, '0');

            await Assert.That(attribute.LocalName).IsEqualTo("val");
            await Assert.That(attribute.Value).IsEqualTo(expected);

            // Validate bitwise actions on value
            for (var i = 0; i < 8; i++)
            {
                var offset = 1 << i;

                element.SetAttribute(new OpenXmlAttribute("w", "val", element.NamespaceUri, Convert.ToString(offset, Base)));

                using (var reader = XmlReader.Create(new StringReader(xml)))
                {
                    await Assert.That(reader.Read()).IsTrue();

                    using (var converting = new XmlConvertingReader(reader, new OpenXmlNamespaceResolver(), true))
                    {
                        element.LoadAttributes(converting);
                    }
                }

                var attribute2 = await Assert.That(element.GetAttributes()).HasSingleItem();

                int GetExpectedValue()
                {
                    if (valueIsTrue)
                    {
                        return newValue | offset;
                    }

                    if (offset == newValue)
                    {
                        return 0;
                    }

                    return offset;
                }

                var expectedValue = GetExpectedValue();
                var expected2 = Convert.ToString(expectedValue, Base).PadLeft(Padding, '0');

                await Assert.That(attribute2.LocalName).IsEqualTo("val");
                await Assert.That(StringComparer.OrdinalIgnoreCase.Equals(expected2, attribute2.Value)).IsTrue();
            }
        }
    }
}
