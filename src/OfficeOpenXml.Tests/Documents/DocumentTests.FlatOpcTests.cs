// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using System.IO.Packaging;
using DocumentFormat.OpenXml.Packaging;
using static DocumentFormat.OpenXml.Tests.TestAssets;

namespace DocumentFormat.OpenXml.Tests
{
    public abstract partial class DocumentTests<T>
        where T : OpenXmlPackage
    {
        [Test]
        public async Task CanCreateFlatOpcDocuments1()
        {
            using (var inputStream = GetStream(Path))
            using (var source = Open(inputStream, false))
            {
                var flatOpcDoc = source.ToFlatOpcDocument();

                using (var dest = FromFlatOpcDocument(flatOpcDoc))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Test]
        public async Task CanCreateFlatOpcDocuments2()
        {
            using (var inputStream = GetStream(Path))
            using (var source = Open(inputStream, false))
            {
                var flatOpcDoc = source.ToFlatOpcDocument();

                using (var stream = new MemoryStream())
                using (FromFlatOpcDocument(flatOpcDoc, stream, false))
                using (var dest = Open(stream, false))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Test]
        public async Task CanCreateFlatOpcDocuments3()
        {
            using (var inputStream = GetStream(Path))
            using (var source = Open(inputStream, false))
            {
                var flatOpcDoc = source.ToFlatOpcDocument();

                using (var tempFile = TemporaryFile.Create())
                using (FromFlatOpcDocument(flatOpcDoc, tempFile.Path, false))
                using (var dest = Open(tempFile.Path, false))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Test]
        public async Task CanCreateFlatOpcDocuments4()
        {
            using (var inputStream = GetStream(Path))
            using (var source = Open(inputStream, false))
            {
                var flatOpcDoc = source.ToFlatOpcDocument();

                using (var stream = new MemoryStream())
                using (var package = Package.Open(stream, FileMode.Create, FileAccess.ReadWrite))
                using (var dest = FromFlatOpcDocument(flatOpcDoc, package))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Test]
        public async Task CanCreateFlatOpcDocuments5()
        {
            using (var inputStream = GetStream(Path))
            using (var source = Open(inputStream, false))
            {
                var flatOpcString = source.ToFlatOpcString();

                using (var dest = FromFlatOpcString(flatOpcString))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Test]
        public async Task CanCreateFlatOpcDocuments6()
        {
            using (var inputStream = GetStream(Path))
            using (var source = Open(inputStream, false))
            {
                var flatOpcString = source.ToFlatOpcString();

                using (var stream = new MemoryStream())
                using (FromFlatOpcString(flatOpcString, stream, false))
                using (var dest = Open(stream, false))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Test]
        public async Task CanCreateFlatOpcDocuments7()
        {
            using (var inputStream = GetStream(Path))
            using (var source = Open(inputStream, false))
            {
                var flatOpcString = source.ToFlatOpcString();

                using (var tempFile = TemporaryFile.Create())
                using (FromFlatOpcString(flatOpcString, tempFile.Path, false))
                using (var dest = Open(tempFile.Path, false))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Test]
        public async Task CanCreateFlatOpcDocuments8()
        {
            using (var inputStream = GetStream(Path))
            using (var source = Open(inputStream, false))
            {
                var flatOpcString = source.ToFlatOpcString();

                using (var stream = new MemoryStream())
                using (var package = Package.Open(stream, FileMode.Create, FileAccess.ReadWrite))
                using (var dest = FromFlatOpcString(flatOpcString, package))
                {
                    await PackageAssert.Equal(source, dest);
                }
            }
        }

        [Test]
        public async Task CanCreateFlatOpcDocumentsDynamically()
        {
            using (var stream = new MemoryStream())
            using (var document = Create(stream))
            {
                AddMainPart(document);

                document.Save();

                var opc = document.ToFlatOpcString();
                using (var dest = FromFlatOpcString(opc))
                {
                    await PackageAssert.Equal(document, dest);
                }
            }
        }
    }
}
