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
    OpenXmlGeneratorDataSource data = null!;
    OpenXmlGeneratorServices services = null!;

    [IterationSetup(Target = nameof(CreateServices))]
    public void SetupData() =>
        data = GeneratorData.Read();

    [IterationSetup(Targets = [nameof(WriteSchemas), nameof(WriteSchematrons), nameof(WriteParts), nameof(WriteLinq)])]
    public void SetupServices()
    {
        SetupData();
        services = CreateServices();
    }

    [Benchmark]
    public object ReadData() => GeneratorData.Read();

    [Benchmark]
    public OpenXmlGeneratorServices CreateServices() => new(data);

    [Benchmark]
    public int WriteSchemas() =>
        data.Namespaces.Sum(schema => Write(_ => _.GetDataModelSyntax(services, schema)));

    /// <summary>
    /// The part of <see cref="WriteSchemas"/> that finds, parses and writes the schematron rules.
    /// </summary>
    [Benchmark]
    public int WriteSchematrons() =>
        Write(writer =>
        {
            foreach (var type in data.Namespaces.SelectMany(_ => _.Types).Where(_ => !_.IsAbstract))
            {
                StringSchematronVisitor.WriteSchematrons(writer, "builder", services.GetSchematrons(type.Name.QName));
            }
        });

    [Benchmark]
    public int WriteParts() =>
        data.Parts
            .Concat(data.Packages)
            .Sum(part => Write(_ => _.WritePart(services, part)));

    [Benchmark]
    public int WriteLinq() =>
        services.GenerateLinqFiles().Sum(_ => _.Contents.Length);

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
