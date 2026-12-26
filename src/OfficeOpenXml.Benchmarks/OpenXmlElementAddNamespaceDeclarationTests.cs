// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using BenchmarkDotNet.Attributes;
using OfficeOpenXml.Drawing.ChartDrawing;

namespace OfficeOpenXml.Benchmarks;

public class OpenXmlElementAddNamespaceDeclarationTests
{
    [IterationSetup]
    public void Setup() => element = new TextBody();

    [Benchmark]
    public void AddNamespaceDeclaration() => element.AddNamespaceDeclaration("test", "test");

    OpenXmlElement element = null!;
}
