// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using BenchmarkDotNet.Configs;
using BenchmarkDotNet.Diagnosers;
using BenchmarkDotNet.Exporters;
using BenchmarkDotNet.Exporters.Json;
using BenchmarkDotNet.Loggers;
using BenchmarkDotNet.Running;

namespace OfficeOpenXml.Benchmarks;

public static class Program
{
    public static void Main(string[] input)
    {
        ArgumentNullException.ThrowIfNull(input);

        // Not a benchmark: what a loaded worksheet keeps in memory
        if (input is ["retained", ..])
        {
            RetainedMemory.Run(input);
            return;
        }

        var switcher = new BenchmarkSwitcher(typeof(Program).Assembly);
        var config = new CustomConfig();

        var args = input.Length == 0 ? ["--filter", "*"] : input;

        switcher.Run(args, config);
    }

    class CustomConfig : ManualConfig
    {
        public CustomConfig()
        {
            // Diagnosers
            AddDiagnoser(MemoryDiagnoser.Default);

            // Columns
            AddColumnProvider(DefaultConfig.Instance.GetColumnProviders().ToArray());

            // Loggers
            AddLogger(ConsoleLogger.Default);

            // Exporters
            AddExporter(JsonExporter.FullCompressed);
            AddExporter(MarkdownExporter.GitHub);
        }
    }
}
