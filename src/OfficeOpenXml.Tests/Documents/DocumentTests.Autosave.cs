// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO.Packaging;
using OfficeOpenXml.Packaging;
using static OfficeOpenXml.Tests.TestAssets;

namespace OfficeOpenXml.Tests
{
    public abstract partial class DocumentTests<T>
        where T : OpenXmlPackage
    {
        [Arguments(true)]
        [Arguments(false)]
        [Test]
        public async Task CreateWithAutoSaveTest(bool autosave)
        {
            using (var file = GetStream(Path, false))
            using (var sourcePackage = Open(file, false))
            {
                using (var ms = new MemoryStream())
                {
                    using (var createdPackage = Create(ms, autosave))
                    {
                        DuplicateMainPart(sourcePackage, createdPackage);
                        await Assert.That(createdPackage.MainPart().RootElement).IsNotNull();
                    }

                    using (var createdPackage = Open(ms, false))
                    {
                        if (autosave)
                        {
                            await Assert.That(createdPackage.MainPart().RootElement).IsNotNull();
                        }
                        else
                        {
                            await Assert.That(createdPackage.MainPart().RootElement).IsNull();
                        }
                    }
                }
            }
        }

        [Test]
        [Arguments(true)]
        public async Task DefaultStreamReadWriteAutosave(bool autosave)
        {
            using (var stream = OpenFile(Path, true))
            {
                string expected;

                using (var package = stream.Open(true, new OpenSettings
                       {
                           AutoSave = autosave
                       }))
                {
                    expected = package.MainPart().RootElement.FirstChild?.InnerText;
                    package.MainPart().RootElement.FirstChild.Remove();

                    if (autosave)
                    {
                        expected = package.MainPart().RootElement.FirstChild?.InnerText;
                    }
                }

                using (var package = stream.Open(true, new OpenSettings
                       {
                           AutoSave = false
                       }))
                {
                    var actual = package.MainPart().RootElement.FirstChild?.InnerText;

                    await Assert.That(actual).IsEqualTo(expected);
                }
            }
        }

        [Test]
        public async Task CreateWithNoAutoSaveTest()
        {
            using (var file = GetStream(Path, false))
            using (var sourcePackage = Open(file, false))
            {
                using (var ms = new MemoryStream())
                {
                    using (var createdPackage = Create(ms))
                    {
                        DuplicateMainPart(sourcePackage, createdPackage);
                        await Assert.That(createdPackage.MainPart().RootElement).IsNotNull();
                    }

                    using (var createdPackage = Open(ms, false))
                    {
                        await Assert.That(createdPackage.MainPart().RootElement).IsNotNull();
                    }
                }
            }
        }

        [Test]
        public async Task DefaultStreamReadOnly()
        {
            using (var file = OpenFile(Path, FileAccess.Read))
            using (var stream = file.Open())
            {
                await Assert.That(stream.CanWrite).IsFalse();

                Assert.ThrowsExactly<OpenXmlPackageException>(() =>
                {
                    using (var package = Open(stream, true))
                    {
                    }
                });
            }
        }

        [Test]
        public void DefaultStreamWrite()
        {
            using (var file = OpenFile(Path, FileAccess.Write))
            using (var stream = file.Open())
            {
                Assert.Throws<OpenXmlPackageException>(() =>
                {
                    using (var package = Open(stream, true))
                    {
                    }
                });
            }
        }

        [Test]
        [Arguments(true)]
        [Arguments(false)]
        public async Task DefaultWithFilePath(bool isEditable)
        {
            using (var file = OpenFile(Path, FileAccess.ReadWrite))
            using (var package = Open(file.Path, isEditable))
            {
                await Assert.That(package).IsNotNull();
            }
        }

        [Test]
        [Arguments(FileAccess.Read)]
        [Arguments(FileAccess.ReadWrite)]
        public async Task OpenPackageWord(FileAccess access)
        {
            using (var file = OpenFile(Path, access))
            {
                using (var p = Package.Open(file.Path, FileMode.Open, access))
                using (var package = Open(p))
                {
                    await Assert.That(package).IsNotNull();
                }
            }
        }

        [Test]
        [Arguments(true, true)]
        [Arguments(false, true)]
        [Arguments(true, false)]
        [Arguments(false, false)]
        public async Task AutoSaveStream(bool edit, bool autosave)
        {
            using (var stream = OpenFile(Path, true))
            {
                string expected;

                using (var package = stream.Open(edit, new OpenSettings
                       {
                           AutoSave = autosave
                       }))
                {
                    expected = package.MainPart().RootElement.FirstChild?.InnerText;
                    package.MainPart().RootElement.FirstChild.Remove();

                    if (autosave && edit)
                    {
                        expected = package.MainPart().RootElement.FirstChild?.InnerText;
                    }
                }

                using (var package = stream.Open(false, new OpenSettings
                       {
                           AutoSave = false
                       }))
                {
                    var actual = package.MainPart().RootElement.FirstChild?.InnerText;

                    await Assert.That(actual).IsEqualTo(expected);
                }
            }
        }

        [Test]
        [Arguments(FileFormatVersions.Office2007, MarkupCompatibilityProcessMode.ProcessLoadedPartsOnly)]
        [Arguments(FileFormatVersions.Office2007, MarkupCompatibilityProcessMode.ProcessAllParts)]
        [Arguments(FileFormatVersions.Office2007, MarkupCompatibilityProcessMode.NoProcess)]
        public async Task OpenMcPackage(FileFormatVersions format, MarkupCompatibilityProcessMode mcMode)
        {
            using (var file = OpenFile(Path, true))
            {
                var settings = new OpenSettings
                {
                    MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(mcMode, format)
                };

                using (var package = file.Open(true, settings))
                {
                    await Assert.That(package).IsNotNull();
                }
            }
        }

        [Test]
        public async Task PartsShouldBeEncodedWithUTF8WithoutBOM()
        {
            using (var ms = new MemoryStream())
            {
                using (var package = Create(ms))
                {
                    AddMainPart(package);
                }

                using (var package = Open(ms, false))
                {
                    var part = package.MainPart();

                    using (var stream = part.GetStream())
                    using (var msPart = new MemoryStream())
                    {
                        stream.CopyTo(msPart);
                        var bytes = msPart.ToArray();

                        await Assert.That(bytes).IsNotEmpty();

                        var preamble = Encoding.UTF8.GetPreamble();

                        await Assert.That(preamble.Where((b, i) => b == bytes[i])).IsEmpty();
                    }
                }
            }
        }
    }
}
