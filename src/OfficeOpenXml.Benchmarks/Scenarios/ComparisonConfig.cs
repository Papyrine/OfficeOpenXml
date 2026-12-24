using BenchmarkDotNet.Columns;
using BenchmarkDotNet.Configs;
using BenchmarkDotNet.Engines;
using BenchmarkDotNet.Jobs;

namespace OfficeOpenXml.Benchmarks;

/// <summary>
/// Runs a benchmark on upstream's package and on this library.
/// </summary>
/// <remarks>
/// BenchmarkDotNet builds this project again for each job, and the argument switches the reference and the usings.
/// So both run the same code, in processes that only have one of the libraries.
/// </remarks>
public class ComparisonConfig : ManualConfig
{
    // The startup of a process changes how the code is optimized, which can matter more than the difference between
    // the libraries. So each benchmark runs in several
    public ComparisonConfig()
        : this(Job.Default.WithLaunchCount(3).WithWarmupCount(8).WithIterationCount(12))
    {
    }

    protected ComparisonConfig(Job job)
    {
        AddJob(job.WithId("Upstream").WithArguments([new MsBuildArgument("/p:Upstream=true")]).AsBaseline());
        AddJob(job.WithId("Fork"));
        HideColumns(Column.Arguments);
    }
}

/// <summary>
/// The same, but only measures the first call in each process.
/// </summary>
public class StartupComparisonConfig() :
    ComparisonConfig(Job.Default.WithStrategy(RunStrategy.ColdStart).WithLaunchCount(20).WithIterationCount(1));
