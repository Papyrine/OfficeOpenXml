// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Collections.Generic;
using System.Xml;
using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Packaging;
using NSubstitute;

namespace DocumentFormat.OpenXml.Tests
{
    public class OpenXmlElementContextTests
    {
        [Test]
        public async Task DefaultMarkupCompatibilitySettings()
        {
            var context = new OpenXmlElementContext(new OpenXmlNamespaceResolver());

            await Assert.That(context.MCSettings).IsNotNull();
            await Assert.That(context.MCSettings).IsSameReferenceAs(context.MCSettings);

            await Assert.That(context.MCSettings.ProcessMode).IsEqualTo(MarkupCompatibilityProcessMode.NoProcess);
            await Assert.That(context.MCSettings.TargetFileFormatVersions).IsEqualTo(FileFormatVersions.Office2007.AndLater());
        }

        [Test]
        public async Task SetMarkupCompatibility()
        {
            var context = new OpenXmlElementContext(new OpenXmlNamespaceResolver());
            var settings = new MarkupCompatibilityProcessSettings(MarkupCompatibilityProcessMode.NoProcess, FileFormatVersions.Office2010);

            context.MCSettings = settings;

            await Assert.That(context.MCSettings).IsSameReferenceAs(settings);
        }

        [MethodDataSource(nameof(GetXmlReaders))]
        [Test]
        public async Task XmlReaderSettingsSet(XmlReaderSettings settings)
        {
            await Assert.That(settings.DtdProcessing).IsEqualTo(DtdProcessing.Prohibit);

            await Assert.That(settings.IgnoreWhitespace).IsFalse();
            await Assert.That(settings.NameTable).IsTypeOf<NameTable>();
        }

        [Test]
        public async Task LazySteps() =>
            // This may become a public property at some point
            await Assert.That(OpenXmlElementContext.LazySteps).IsEqualTo(3);

        [Test]
        public async Task ElementInsertingEventTest()
        {
            var context = new OpenXmlElementContext(new OpenXmlNamespaceResolver());
            var element = Substitute.For<OpenXmlElement>();
            var parent = Substitute.For<OpenXmlElement>();

            context.ElementInsertingEvent(element, element);

            object sender = null;
            ElementEventArgs args = null;

            context.ElementInserting += (s, e) =>
            {
                sender = s;
                args = e;
            };

            context.ElementInsertingEvent(element, element);

            await Assert.That(args).IsNotNull();
            await Assert.That(sender).IsSameReferenceAs(context);
            await Assert.That(args.Element).IsSameReferenceAs(element);
            await Assert.That(args.ParentElement).IsSameReferenceAs(element);
        }

        [Test]
        public async Task ElementInsertedEventTest()
        {
            var context = new OpenXmlElementContext(new OpenXmlNamespaceResolver());
            var element = Substitute.For<OpenXmlElement>();
            var parent = Substitute.For<OpenXmlElement>();

            context.ElementInsertedEvent(element, element);

            object sender = null;
            ElementEventArgs args = null;

            context.ElementInserted += (s, e) =>
            {
                sender = s;
                args = e;
            };

            context.ElementInsertedEvent(element, element);

            await Assert.That(args).IsNotNull();
            await Assert.That(sender).IsSameReferenceAs(context);
            await Assert.That(args.Element).IsSameReferenceAs(element);
            await Assert.That(args.ParentElement).IsSameReferenceAs(element);
        }

        [Test]
        public async Task ElementRemovingEventTest()
        {
            var context = new OpenXmlElementContext(new OpenXmlNamespaceResolver());
            var element = Substitute.For<OpenXmlElement>();
            var parent = Substitute.For<OpenXmlElement>();

            context.ElementRemovingEvent(element, element);

            object sender = null;
            ElementEventArgs args = null;

            context.ElementRemoving += (s, e) =>
            {
                sender = s;
                args = e;
            };

            context.ElementRemovingEvent(element, element);

            await Assert.That(args).IsNotNull();
            await Assert.That(sender).IsSameReferenceAs(context);
            await Assert.That(args.Element).IsSameReferenceAs(element);
            await Assert.That(args.ParentElement).IsSameReferenceAs(element);
        }

        [Test]
        public async Task ElementRemovedEventTest()
        {
            var context = new OpenXmlElementContext(new OpenXmlNamespaceResolver());
            var element = Substitute.For<OpenXmlElement>();
            var parent = Substitute.For<OpenXmlElement>();

            context.ElementRemovedEvent(element, element);

            object sender = null;
            ElementEventArgs args = null;

            context.ElementRemoved += (s, e) =>
            {
                sender = s;
                args = e;
            };

            context.ElementRemovedEvent(element, element);

            await Assert.That(args).IsNotNull();
            await Assert.That(sender).IsSameReferenceAs(context);
            await Assert.That(args.Element).IsSameReferenceAs(element);
            await Assert.That(args.ParentElement).IsSameReferenceAs(element);
        }

        public static IEnumerable<Func<XmlReaderSettings>> GetXmlReaders()
        {
            yield return () => new OpenXmlElementContext(new OpenXmlNamespaceResolver()).XmlReaderSettings;
            yield return () => OpenXmlElementContext.CreateDefaultXmlReaderSettings();
        }
    }
}
