// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Experimental;

namespace OfficeOpenXml.Tests.Documents;

public class FlatOpcAndCloningTests
{
    [Test]
    public async Task DocumentsHaveIdenticalParts()
    {
        // Arrange
        using var stream = TestAssets.GetStream(TestAssets.TestFiles.HelloWorldDocx);
        using var docxDocument = WordprocessingDocument.Open(stream, false);

        using var xml = TestAssets.GetStream(TestAssets.TestFiles.HelloWorldFlatOpc);
        using var flatOpcDocument = WordprocessingDocument.FromFlatOpcDocument(XDocument.Load(xml));

        // Act
        var docxPackageParts = docxDocument.GetPackage().GetParts().ToList();
        var flatOpcPackageParts = flatOpcDocument.GetPackage().GetParts().ToList();

        // Assert
        await Assert.That(docxPackageParts.Select(p => p.Uri).SequenceEqual(flatOpcPackageParts.Select(p => p.Uri))).IsTrue();
    }

    [Test]
    public async Task CanCloneDocxDocument()
    {
        // Arrange
        using var stream = TestAssets.GetStream(TestAssets.TestFiles.HelloWorldDocx);
        using var docxDocument = WordprocessingDocument.Open(stream, false);

        // Act and Assert (no exception thrown)
        using OpenXmlPackage clone = docxDocument.Clone();

        await Assert.That(clone).IsNotNull();
    }

    [Test]
    public async Task CanCloneFlatOpcDocument()
    {
        // Arrange
        using var xml = TestAssets.GetStream(TestAssets.TestFiles.HelloWorldFlatOpc);
        using var flatOpcDocument = WordprocessingDocument.FromFlatOpcDocument(XDocument.Load(xml));

        // Act and Assert (no exception thrown)
        using OpenXmlPackage clone = flatOpcDocument.Clone();

        await Assert.That(clone).IsNotNull();
    }
}
