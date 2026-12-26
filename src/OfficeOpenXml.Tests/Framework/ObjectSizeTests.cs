// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#if NET
using ObjectLayoutInspector;

namespace OfficeOpenXml.Framework.Tests;

public class ObjectSizeTests
{
    [Arguments(typeof(TestOpenXmlElement), 40, 56, 0, 5)]
    [Arguments(typeof(TestOpenXmlElement.FeatureCollection), 16, 32, 0, 2)]
    [Arguments(typeof(TestOpenXmlPackage), 24, 40, 3, 5)]
    [Arguments(typeof(TestOpenXmlPackage.FeatureCollection), 96, 112, 0, 11)]
    [Arguments(typeof(TestOpenXmlPart), 32, 48, 7, 5)]
    [Arguments(typeof(TestOpenXmlPart.FeatureCollection), 48, 64, 0, 5)]
    [Arguments(typeof(TestOpenXmlPartContainer), 8, 24, 0, 1)]
    [Arguments(typeof(TestOpenXmlCompositeElement), 48, 64, 0, 6)]
    [Arguments(typeof(TestOpenXmlLeafElement), 48, 64, 0, 6)]
    [Arguments(typeof(TestOpenXmlLeafTextElement), 56, 72, 0, 7)]
    [Arguments(typeof(OpenXmlUnknownElement), 80, 96, 0, 10)]
    [Arguments(typeof(StringValue), 16, 32, 6, 4)]
    [Arguments(typeof(BooleanValue), 16, 32, 4, 6)]
    [Arguments(typeof(Int32Value), 16, 32, 1, 6)]
    [Arguments(typeof(DoubleValue), 24, 40, 5, 6)]
    [Test]
    public async Task VerifySize(Type type, int size, int fullSize, int padding, int fieldCount)
    {
        // Arrange
        var layout = TypeLayout.GetLayout(type);

        Console.WriteLine($"typeof({GetTypeName(type)}), {layout.Size}, {layout.FullSize}, {layout.Paddings}, {layout.Fields.Length}");
        Console.WriteLine(layout.ToString());

        // Assert
        await Assert.That(layout.Size).IsEqualTo(size);
        await Assert.That(layout.FullSize).IsEqualTo(fullSize);
        await Assert.That(layout.Paddings).IsEqualTo(padding);
        await Assert.That(layout.Fields.Length).IsEqualTo(fieldCount);
    }

    static string GetTypeName(Type type) => type.FullName!.Substring(type.FullName.IndexOf('+') + 1).Replace('+', '.');

    sealed class TestOpenXmlElement : OpenXmlElement
    {
        public override bool HasChildren => throw new NotImplementedException();

        public override void RemoveAllChildren() => throw new NotImplementedException();

        internal override void WriteContentTo(XmlWriter w) => throw new NotImplementedException();

        private protected override void Populate(XmlReader xmlReader, OpenXmlLoadMode loadMode, OpenXmlElementContext? context) => throw new NotImplementedException();

        internal class FeatureCollection() : ElementFeatureCollection(null!);
    }

    sealed class TestOpenXmlPackage : OpenXmlPackage
    {
        internal sealed class FeatureCollection() : PackageFeatureCollection(null!);
    }

    sealed class TestOpenXmlPart : OpenXmlPart
    {
        public override string RelationshipType => throw new NotImplementedException();

        internal sealed class FeatureCollection() : PartFeatureCollection(null!);
    }

    sealed class TestOpenXmlPartContainer : OpenXmlPartContainer
    {
        internal override OpenXmlPackage InternalOpenXmlPackage => throw new NotImplementedException();

        internal override OpenXmlPart ThisOpenXmlPart => throw new NotImplementedException();

        internal override IRelationshipCollection Relationships => throw new NotImplementedException();

        protected override void ThrowIfObjectDisposed() => throw new NotImplementedException();

        internal override void FindAllReachableParts(IDictionary<OpenXmlPart, bool> reachableParts) => throw new NotImplementedException();
    }

    sealed class TestOpenXmlCompositeElement : OpenXmlCompositeElement
    {
    }

    sealed class TestOpenXmlLeafElement : OpenXmlLeafElement
    {
    }

    sealed class TestOpenXmlLeafTextElement : OpenXmlLeafTextElement
    {
    }
}

#endif
