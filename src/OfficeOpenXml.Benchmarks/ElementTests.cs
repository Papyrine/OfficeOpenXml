// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml;
using BenchmarkDotNet.Attributes;

namespace OfficeOpenXml.Benchmarks;

public class ElementTests
{
    [Benchmark]
    public object Construction()
    {
        var element = new TestElement();

        // Force features to be created
        return element.Features;
    }

    class TestElement : OpenXmlElement
    {
        public override bool HasChildren => throw new NotImplementedException();

        public override void RemoveAllChildren() => throw new NotImplementedException();

        internal override void WriteContentTo(XmlWriter w) => throw new NotImplementedException();

        private protected override void Populate(XmlReader xmlReader, OpenXmlLoadMode loadMode, OpenXmlElementContext? context) => throw new NotImplementedException();
    }
}
