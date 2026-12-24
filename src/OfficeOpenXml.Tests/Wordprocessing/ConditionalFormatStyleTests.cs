// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.IO;
using System.Xml;
using DocumentFormat.OpenXml.Features;

namespace DocumentFormat.OpenXml.Wordprocessing
{
    public class ConditionalFormatStyleTests
    {
        [Arguments("firstRow", "true", 1 << 11)]
        [Arguments("firstRow", "1", 1 << 11)]
        [Arguments("firstRow", "false", 1 << 11)]

        [Arguments("lastRow", "true", 1 << 10)]
        [Arguments("lastRow", "1", 1 << 10)]
        [Arguments("lastRow", "false", 1 << 10)]

        [Arguments("firstColumn", "true", 1 << 9)]
        [Arguments("firstColumn", "1", 1 << 9)]
        [Arguments("firstColumn", "false", 1 << 9)]

        [Arguments("lastColumn", "true", 1 << 8)]
        [Arguments("lastColumn", "1", 1 << 8)]
        [Arguments("lastColumn", "false", 1 << 8)]

        [Arguments("oddVBand", "true", 1 << 7)]
        [Arguments("oddVBand", "1", 1 << 7)]
        [Arguments("oddVBand", "false", 1 << 7)]

        [Arguments("evenVBand", "true", 1 << 6)]
        [Arguments("evenVBand", "1", 1 << 6)]
        [Arguments("evenVBand", "false", 1 << 6)]

        [Arguments("oddHBand", "true", 1 << 5)]
        [Arguments("oddHBand", "1", 1 << 5)]
        [Arguments("oddHBand", "false", 1 << 5)]

        [Arguments("evenHBand", "true", 1 << 4)]
        [Arguments("evenHBand", "1", 1 << 4)]
        [Arguments("evenHBand", "false", 1 << 4)]

        [Arguments("firstRowLastColumn", "true", 1 << 3)]
        [Arguments("firstRowLastColumn", "1", 1 << 3)]
        [Arguments("firstRowLastColumn", "false", 1 << 3)]

        [Arguments("firstRowFirstColumn", "true", 1 << 2)]
        [Arguments("firstRowFirstColumn", "1", 1 << 2)]
        [Arguments("firstRowFirstColumn", "false", 1 << 2)]

        [Arguments("lastRowFirstColumn", "true", 1 << 1)]
        [Arguments("lastRowFirstColumn", "1", 1 << 1)]
        [Arguments("lastRowFirstColumn", "false", 1 << 1)]

        [Arguments("lastRowLastColumn", "true", 1)]
        [Arguments("lastRowLastColumn", "1", 1)]
        [Arguments("lastRowLastColumn", "false", 1)]
        [Test]
        public async Task ConditionalFormatStyleTranslationTests(string localName, string value, int newValue)
        {
            const int Padding = 12;
            const int Base = 2;

            var valueIsTrue = value == "true" || value == "1";

            var element = new ConditionalFormatStyle();
            var xml = $"<w:{element.LocalName} xmlns:w=\"{element.NamespaceUri}\" w:{localName}=\"{value}\" />";

            element.OuterXml = xml;

            await Assert.That(element.HasAttributes).IsTrue();
            var attribute = await Assert.That(element.GetAttributes()).HasSingleItem();

            var expected = valueIsTrue ? Convert.ToString(newValue, Base).PadLeft(Padding, '0') : new string('0', Padding);

            await Assert.That(attribute.LocalName).IsEqualTo("val");
            await Assert.That(attribute.Value).IsEqualTo(expected);

            // Validate bitwise actions on value
            for (var i = 0; i < 12; i++)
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
