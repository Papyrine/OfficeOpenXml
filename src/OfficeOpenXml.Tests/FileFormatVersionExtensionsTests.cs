// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using NSubstitute;
using OfficeOpenXml.Packaging;

namespace OfficeOpenXml.Tests
{
    public class FileFormatVersionExtensionsTests
    {
        [Arguments(FileFormatVersions.None, false)]
        [Arguments(FileFormatVersions.Office2007, true)]
        [Arguments(FileFormatVersions.Office2010, true)]
        [Arguments(FileFormatVersions.Office2013, true)]
        [Arguments(FileFormatVersions.Office2016, true)]
        [Arguments(FileFormatVersions.Office2019, true)]
        [Arguments(FileFormatVersions.Office2021, true)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010, false)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2013, false)]
        [Arguments(FileFormatVersions.Office2010 | FileFormatVersions.Office2013, false)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2013, false)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2016, false)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2013 | FileFormatVersions.Office2016, false)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2013 | FileFormatVersions.Office2016 | FileFormatVersions.Office2019, false)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2013 | FileFormatVersions.Office2016 | FileFormatVersions.Office2019 | FileFormatVersions.Office2021, false)]
        [Test]
        public async Task CheckAny(FileFormatVersions version, bool expected) => await Assert.That(version.Any()).IsEqualTo(expected);

        [Arguments(FileFormatVersions.None, false)]
        [Arguments(FileFormatVersions.Office2007, false)]
        [Arguments(FileFormatVersions.Office2010, false)]
        [Arguments(FileFormatVersions.Office2013, false)]
        [Arguments(FileFormatVersions.Office2016, false)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010, false)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2013, false)]
        [Arguments(FileFormatVersions.Office2010 | FileFormatVersions.Office2013, false)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2013, false)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2013 | FileFormatVersions.Office2016, false)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2013 | FileFormatVersions.Office2016 | FileFormatVersions.Office2019, false)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2013 | FileFormatVersions.Office2016 | FileFormatVersions.Office2019 | FileFormatVersions.Office2021, false)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2013 | FileFormatVersions.Office2016 | FileFormatVersions.Office2019 | FileFormatVersions.Office2021 | FileFormatVersions.Microsoft365, true)]
        [Test]
        public async Task CheckAll(FileFormatVersions version, bool expected) => await Assert.That(version.All()).IsEqualTo(expected);

        [Test]
        public async Task AndLater()
        {
            var versions = Enum.GetValues(typeof(FileFormatVersions))
                .Cast<FileFormatVersions>()
                .Where(_ => _ != FileFormatVersions.None)
                .OrderBy(_ => _)
                .ToList();

            await Assert.That(versions).Count().IsEqualTo(7);
            for (var i = 0; i < versions.Count; i++)
            {
                await Assert.That(versions[i].AndLater()).IsEqualTo(versions.Skip(i).Aggregate((all, version) => all | version));
            }
        }

        [Arguments(FileFormatVersions.None)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010)]
        [Arguments(FileFormatVersions.Office2010 | FileFormatVersions.Office2013)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2013)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2016)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2013 | FileFormatVersions.Office2016)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2013 | FileFormatVersions.Office2016 | FileFormatVersions.Office2019)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010 | FileFormatVersions.Office2013 | FileFormatVersions.Office2016 | FileFormatVersions.Office2019 | FileFormatVersions.Office2021)]
        [Test]
        public void AndLaterExceptions(FileFormatVersions version) => Assert.ThrowsExactly<ArgumentOutOfRangeException>(nameof(version), () => version.AndLater());

        [Arguments(FileFormatVersions.Office2007, FileFormatVersions.Office2007, true)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010, FileFormatVersions.Office2007, true)]
        [Arguments(FileFormatVersions.Office2010, FileFormatVersions.Office2007, true)]
        [Arguments(FileFormatVersions.Office2013, FileFormatVersions.Office2007, true)]
        [Arguments(FileFormatVersions.Office2016, FileFormatVersions.Office2007, true)]
        [Arguments(FileFormatVersions.Office2019, FileFormatVersions.Office2007, true)]
        [Arguments(FileFormatVersions.Office2021, FileFormatVersions.Office2007, true)]
        [Arguments(FileFormatVersions.Office2007, FileFormatVersions.Office2010, false)]
        [Arguments(FileFormatVersions.Office2010, FileFormatVersions.Office2010, true)]
        [Arguments(FileFormatVersions.Office2010 | FileFormatVersions.Office2013, FileFormatVersions.Office2010, true)]
        [Arguments(FileFormatVersions.Office2013, FileFormatVersions.Office2010, true)]
        [Arguments(FileFormatVersions.Office2016, FileFormatVersions.Office2010, true)]
        [Arguments(FileFormatVersions.Office2019, FileFormatVersions.Office2010, true)]
        [Arguments(FileFormatVersions.Office2021, FileFormatVersions.Office2010, true)]
        [Arguments(FileFormatVersions.Office2007, FileFormatVersions.Office2013, false)]
        [Arguments(FileFormatVersions.Office2010, FileFormatVersions.Office2013, false)]
        [Arguments(FileFormatVersions.Office2013, FileFormatVersions.Office2013, true)]
        [Arguments(FileFormatVersions.Office2016, FileFormatVersions.Office2013, true)]
        [Arguments(FileFormatVersions.Office2019, FileFormatVersions.Office2013, true)]
        [Arguments(FileFormatVersions.Office2021, FileFormatVersions.Office2013, true)]
        [Arguments(FileFormatVersions.Office2013 | FileFormatVersions.Office2016, FileFormatVersions.Office2013, true)]
        [Arguments(FileFormatVersions.Office2007, FileFormatVersions.Office2016, false)]
        [Arguments(FileFormatVersions.Office2010, FileFormatVersions.Office2016, false)]
        [Arguments(FileFormatVersions.Office2013, FileFormatVersions.Office2016, false)]
        [Arguments(FileFormatVersions.Office2016, FileFormatVersions.Office2016, true)]
        [Arguments(FileFormatVersions.Office2021, FileFormatVersions.Office2016, true)]
        [Arguments(FileFormatVersions.Office2016 | FileFormatVersions.Office2019, FileFormatVersions.Office2016, true)]
        [Arguments(FileFormatVersions.Office2007, FileFormatVersions.Office2019, false)]
        [Arguments(FileFormatVersions.Office2010, FileFormatVersions.Office2019, false)]
        [Arguments(FileFormatVersions.Office2013, FileFormatVersions.Office2019, false)]
        [Arguments(FileFormatVersions.Office2016, FileFormatVersions.Office2019, false)]
        [Arguments(FileFormatVersions.Office2019, FileFormatVersions.Office2019, true)]
        [Arguments(FileFormatVersions.Office2021, FileFormatVersions.Office2019, true)]

        [Test]
        public async Task CheckAtLeast(FileFormatVersions version, FileFormatVersions minimum, bool expected) => await Assert.That(version.AtLeast(minimum)).IsEqualTo(expected);

        [Arguments((FileFormatVersions)(2 << 6))]
        [Test]
        public void AtLeastExceptions(FileFormatVersions version)
        {
            Assert.ThrowsExactly<ArgumentOutOfRangeException>(nameof(version), () => version.AtLeast(FileFormatVersions.Office2007));
            Assert.ThrowsExactly<ArgumentOutOfRangeException>("minimum", () => FileFormatVersions.Office2007.AtLeast(version));
        }

        [MethodDataSource(nameof(AllOfficeVersions))]
        [Test]
        public async Task ValidateElementThrows(FileFormatVersions version)
        {
            var name = version.ToString().Substring("Office".Length);
            var element = new OfficeNonElement();

            var exception = Assert.ThrowsExactly<InvalidOperationException>(() => version.ThrowIfNotInVersion(element));

            await Assert.That(exception.Message).Contains($" {name} ");
        }

        [MethodDataSource(nameof(AllOfficeVersions))]
        [Test]
        public async Task ValidatePartThrows(FileFormatVersions version)
        {
            var name = version.ToString().Substring("Office".Length);
            var part = Substitute.ForPartsOf<OpenXmlPart>();

            part.IsInVersion(Arg.Any<FileFormatVersions>()).Returns(false);

            var exception = Assert.ThrowsExactly<InvalidOperationException>(() => version.ThrowIfNotInVersion(part));
            await Assert.That(exception.Message).Contains($" {name} ");
        }

        [Arguments(FileFormatVersions.None)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010)]
        [Arguments((FileFormatVersions)(2 << 10))]
        [Test]
        public async Task ArgumentOutOfRangeWhenInvalidForPart(FileFormatVersions version)
        {
            const string ParamName = "version";

            await Assert.That(version == default || !Enum.IsDefined(typeof(FileFormatVersions), version)).IsTrue();

            var part = Substitute.ForPartsOf<OpenXmlPart>();
            part.IsInVersion(Arg.Any<FileFormatVersions>()).Returns(true);

            Assert.ThrowsExactly<ArgumentOutOfRangeException>(ParamName, () => version.ThrowIfNotInVersion(part));
        }

        [Arguments(FileFormatVersions.None)]
        [Arguments(FileFormatVersions.Office2007 | FileFormatVersions.Office2010)]
        [Arguments((FileFormatVersions)(2 << 10))]
        [Test]
        public async Task ArgumentOutOfRangeWhenInvalidForElement(FileFormatVersions version)
        {
            const string ParamName = "version";

            await Assert.That(version == default || !Enum.IsDefined(typeof(FileFormatVersions), version)).IsTrue();

            var element = new Office2007Element();

            Assert.ThrowsExactly<ArgumentOutOfRangeException>(ParamName, () => version.ThrowIfNotInVersion(element));
        }

        public static IEnumerable<FileFormatVersions> AllOfficeVersions() =>
            Enum.GetValues(typeof(FileFormatVersions))
                .Cast<FileFormatVersions>()
                .Where(_ => _ != FileFormatVersions.None);

        class OfficeNonElement : MockedOpenXmlElement
        {
            internal override void ConfigureMetadata(ElementMetadata.Builder builder) => builder.Availability = FileFormatVersions.None;
        }

        class Office2007Element : MockedOpenXmlElement
        {
            internal override void ConfigureMetadata(ElementMetadata.Builder builder) => builder.Availability = FileFormatVersions.Office2007;
        }
    }
}
