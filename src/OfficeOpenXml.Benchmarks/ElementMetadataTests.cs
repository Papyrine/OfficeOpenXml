// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using BenchmarkDotNet.Attributes;

namespace OfficeOpenXml.Benchmarks;

public class ElementMetadataTests
{
    OpenXmlElement element = null!;
    ElementMetadataFactoryFeature provider = null!;

    [GlobalSetup]
    public void Setup()
    {
        element = new AlternateContent();
        provider = new();
    }

    [Benchmark]
    public object CreateWithInstance()
    {
        object o = provider.GetMetadata(element);
        return o; // return the object to make the release build do not optimize it
    }

    [Benchmark]
    public object CreateWithGeneric()
    {
        object o = provider.GetMetadata(new AlternateContent());
        return o; // return the object to make the release build do not optimize it
    }
}
