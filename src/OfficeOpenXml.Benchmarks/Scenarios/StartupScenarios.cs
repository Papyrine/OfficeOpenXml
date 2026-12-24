using BenchmarkDotNet.Attributes;

namespace OfficeOpenXml.Benchmarks;

/// <summary>
/// The first document that a process creates or reads, which is all that a command line tool may do. Most of the time
/// goes to loading the library and compiling its code.
/// </summary>
[Config(typeof(StartupComparisonConfig))]
public class StartupScenarios
{
    readonly WordScenarios word = new();

    [GlobalSetup]
    public void Setup() => word.Setup();

    [Benchmark]
    public long FirstCreate() => word.Create();

    [Benchmark]
    public int FirstReadText() => word.ReadText();
}
