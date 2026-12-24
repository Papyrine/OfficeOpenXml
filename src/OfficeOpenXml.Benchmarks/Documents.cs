// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using BenchmarkDotNet.Attributes;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Tests;

namespace OfficeOpenXml.Benchmarks;

public class Documents
{
    byte[] file;

    [GlobalSetup]
    public void SetupFile()
    {
        using (var stream = TestAssets.GetStream(TestAssets.TestFiles.Complex0docx))
        using (var ms = new MemoryStream())
        {
            stream.CopyTo(ms);
            file = ms.ToArray();
        }
    }

    [Benchmark]
    public void Create()
    {
        using (var stream = new NonwritingStream())
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            doc.AddMainDocumentPart().Document = new();
        }
    }

    [Benchmark]
    public void CreateNoSave()
    {
        using (var stream = new NonwritingStream())
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            doc.AddMainDocumentPart().Document = new();
        }
    }

    [Benchmark]
    public void ReadFile()
    {
        using (var stream = new MemoryStream(file))
        using (var doc = WordprocessingDocument.Open(stream, false))
        {
        }
    }
}
