// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Experimental;
using DocumentFormat.OpenXml.Packaging;

namespace DocumentFormat.OpenXml.Tests.Documents
{
    public class FlatOpcAndCloningTests
    {
        private void PrintPackageParts(List<IPackagePart> packageParts, string title)
        {
            Console.WriteLine(title);

            foreach (var part in packageParts)
            {
                Console.WriteLine($"- Uri: {part.Uri}, ContentType: {part.ContentType}");
            }

            Console.WriteLine(string.Empty);
        }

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

            PrintPackageParts(docxPackageParts, "HelloWorldDocx");
            PrintPackageParts(flatOpcPackageParts, "HelloWorldXml");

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
}
