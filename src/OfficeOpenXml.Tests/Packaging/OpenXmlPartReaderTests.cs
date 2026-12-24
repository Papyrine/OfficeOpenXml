// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System;
using System.IO;
using System.Text;
using DocumentFormat.OpenXml.Features;
using NSubstitute;

namespace DocumentFormat.OpenXml.Packaging.Tests;

public class OpenXmlPartReaderTests
{
    [Test]
    public void ThrowsNull()
    {
        Assert.ThrowsExactly<ArgumentNullException>(() => new OpenXmlPartReader(null!));
        Assert.ThrowsExactly<ArgumentNullException>(() => new OpenXmlPartReader(null!, true));
    }

    [Arguments("<?xml version='1.0' encoding='UTF-8' standalone='yes'?><root/>", "UTF-8", true)]
    [Arguments("<?xml version='1.0' encoding='UTF-32' standalone='yes'?><root/>", "UTF-32", true)]
    [Arguments("<?xml version='1.0' standalone='yes'?><root/>", null, true)]
    [Arguments("<?xml version='1.0' standalone='no'?><root/>", null, false)]
    [Arguments("<?xml version='1.0'?><root/>", null, null)]
    [Arguments("<?xml version='1.0'?>", null, null)]
    [Arguments("<root/>", null, null)]
    [Test]
    public async Task ExtractsInfoFromStream(string xml, string? encoding, bool? standalone)
    {
        var features = new FeatureCollection();
        var elementFactory = Substitute.For<IRootElementFeature>();
        var namespaceResolver = Substitute.For<IOpenXmlNamespaceResolver>();

        features.Set(elementFactory);
        features.Set(namespaceResolver);

        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));

        using (var partReader = new OpenXmlPartReader(stream, features, default))
        {
            await Assert.That(partReader.Encoding).IsEqualTo(encoding);
            await Assert.That(partReader.StandaloneXml).IsEqualTo(standalone);
        }

        // Ensure the part reader did not dispose the stream when it is disposed
        await Assert.That(stream.CanRead).IsTrue();
    }

    [Test]
    public async Task CreateElement()
    {
        // Arrange
        var stream = new MemoryStream();
        ExtendedPart extPart;
        const string xmlContent = """
            <?xml version='1.0' encoding='utf-8' standalone='yes'?>
            <a:root xmlns:a="http://www.tests.com/">
                <a:child>Test</a:child>
                <a:child>Test2</a:child>
            </a:root>
            """;
        const string nsUri = "http://www.tests.com/";
        const string prefix = "a";
        const string localName = "root";
        {
            using (var package = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var workbook = package.AddWorkbookPart();
                extPart = workbook.AddExtendedPart(nsUri, "application/xml", ".xml");

                // Write some custom elements which are unknown to the OpenXmlPartReader
                using (var writer = new StreamWriter(extPart.GetStream(FileMode.Create)))
                {
                    writer.Write(xmlContent);
                }

                var reader = OpenXmlReader.Create(extPart);

                // Assert
                while (reader.Read())
                {
                    await Assert.That(reader.Prefix).IsEqualTo(prefix);
                    await Assert.That(reader.NamespaceUri).IsEqualTo(nsUri);

                    if (!reader.LocalName.Equals(localName))
                    {
                        await Assert.That(reader.LocalName).IsEqualTo("child");
                    }
                    else
                    {
                        await Assert.That(reader.LocalName).IsEqualTo(localName);
                    }
                }
            }
        }
    }
}
