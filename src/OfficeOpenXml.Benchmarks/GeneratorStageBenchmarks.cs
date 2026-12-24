using System.CodeDom.Compiler;
using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Engines;
using OfficeOpenXml.Generator;
using OfficeOpenXml.Generator.Generators.Elements;
using OfficeOpenXml.Generator.Generators.Parts;

namespace OfficeOpenXml.Benchmarks;

/// <summary>
/// The stages of the source generator on the real data, without the compiler.
/// </summary>
/// <remarks>
/// Every measurement starts with newly read models, because a model may cache what it works out. A build only uses them once.
/// </remarks>
public class GeneratorStageBenchmarks
{
    OpenXmlGeneratorDataSource _data;
    OpenXmlGeneratorServices _services;

    [IterationSetup(Target = nameof(CreateServices))]
    public void SetupData() =>
        _data = GeneratorData.Read();

    [IterationSetup(Targets = [nameof(WriteSchemas), nameof(WriteSchematrons), nameof(WriteParts), nameof(WriteLinq)])]
    public void SetupServices()
    {
        SetupData();
        _services = CreateServices();
    }

    [Benchmark]
    public object ReadData() => GeneratorData.Read();

    [Benchmark]
    public OpenXmlGeneratorServices CreateServices() => new(_data);

    [Benchmark]
    public int WriteSchemas() =>
        _data.Namespaces.Sum(schema => Write(_ => _.GetDataModelSyntax(_services, schema)));

    /// <summary>
    /// The part of <see cref="WriteSchemas"/> that finds, parses and writes the schematron rules.
    /// </summary>
    [Benchmark]
    public int WriteSchematrons() =>
        Write(writer =>
        {
            foreach (var type in _data.Namespaces.SelectMany(_ => _.Types).Where(_ => !_.IsAbstract))
            {
                StringSchematronVisitor.WriteSchematrons(writer, "builder", _services.GetSchematrons(type.Name.QName));
            }
        });

    [Benchmark]
    public int WriteParts() =>
        _data.Parts
            .Concat(_data.Packages)
            .Sum(part => Write(_ => _.WritePart(_services, part)));

    [Benchmark]
    public int WriteLinq() =>
        _services.GenerateLinqFiles().Sum(_ => _.Contents.Length);

    static int Write(Action<IndentedTextWriter> write)
    {
        var text = new StringWriter
        {
            NewLine = "\n"
        };
        write(new(text));
        return text.ToString().Length;
    }
}

/// <summary>
/// The same stages in a new process, where the generator is also loaded and compiled by the JIT. That is what a CI build does.
/// </summary>
[SimpleJob(RunStrategy.ColdStart, launchCount: 10, iterationCount: 1, invocationCount: 1)]
public class GeneratorColdStartBenchmarks
{
    [GlobalSetup]
    public void Setup() => _ = GeneratorData.Files;

    [Benchmark]
    public object ReadData() => GeneratorData.Read();

    [Benchmark]
    public int AllStages()
    {
        var stages = new GeneratorStageBenchmarks();
        stages.SetupServices();
        return stages.WriteSchemas() + stages.WriteParts() + stages.WriteLinq();
    }
}
