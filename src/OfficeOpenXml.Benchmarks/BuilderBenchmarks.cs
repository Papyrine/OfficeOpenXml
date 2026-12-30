// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO.Packaging;
using OfficeOpenXml.Features;

namespace OfficeOpenXml.Benchmarks;

public class BuilderBenchmarks
{
    static readonly NoStorage noStorage = new();

    TestBuilder builder = null!;

    [GlobalSetup]
    public void Setup() => builder = (TestBuilder) CreateBuilder();

    [Benchmark(Baseline = true)]
    public object CreateRaw() => new MyPackage();

    [Benchmark]
    public object CreateBuilder()
    {
        var builder = new TestBuilder();

        for (var i = 0; i < 2; i++)
        {
            builder
                .Use((package, next) =>
                {
                    package.Count++;
                    next(package);
                });
        }

        // Create a single instance
        _ = builder.Build();

        return builder;
    }

    [Benchmark]
    public object NewBuilder()
    {
        var builder = (TestBuilder)this.builder.Clone();

        return builder.OpenEmpty();
    }

    [Benchmark]
    public object NewBuilderWithPipeline()
    {
        var builder = (TestBuilder)this.builder.Clone();

        builder.Use((package, next) =>
        {
            next(package);
        });

        return builder.OpenEmpty();
    }

    [Benchmark]
    public object SubsequentCall() => builder.OpenEmpty();

    class TestBuilder(TestBuilder? builder = null) : OpenXmlPackageBuilder<MyPackage>(builder)
    {
        public override MyPackage Create() => new();

        public override OpenXmlPackageBuilder<MyPackage> Clone() => new TestBuilder(this);

        public OpenXmlPackage OpenEmpty() => Build().Create(noStorage);
    }

    sealed class MyPackage : OpenXmlPackage
    {
        public int Count { get; set; }
    }

    // Leaves the package without storage, so that only the builder is measured
    sealed class NoStorage : PackageFeatureBase
    {
        protected override Package Package => throw new NotSupportedException();

        public override void Register(IFeatureCollection features)
        {
        }
    }
}
