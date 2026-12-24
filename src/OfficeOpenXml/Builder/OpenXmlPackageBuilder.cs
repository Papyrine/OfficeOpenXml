// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Diagnostics.CodeAnalysis;
using OfficeOpenXml.Packaging;

abstract class OpenXmlPackageBuilder<TPackage> : IPackageBuilder<TPackage>
    where TPackage : OpenXmlPackage
{
    Dictionary<string, object?>? properties;
    PackageDelegate<TPackage>? pipeline;
    bool isLocked;
    List<Func<PackageDelegate<TPackage>, PackageDelegate<TPackage>>>? middleware;

    public IDictionary<string, object?> Properties => properties ??= [];

    internal OpenXmlPackageBuilder(OpenXmlPackageBuilder<TPackage>? parent)
    {
        if (parent is not null)
        {
            pipeline = parent.pipeline;

            if (parent.middleware is not null)
            {
                middleware = [.. parent.middleware];
            }

            if (parent.properties is not null)
            {
                properties = [with(parent.properties)];
            }
        }
    }

    public IPackageBuilder<TPackage> Use(Func<PackageDelegate<TPackage>, PackageDelegate<TPackage>> configure)
    {
        if (isLocked)
        {
            throw new InvalidOperationException("Middleware cannot be added after pipeline has been built. Call `.New()` to create a copy that can be added to.");
        }

        // Any potentially stored pipeline from previous builders are no longer valid as we have added a new middleware
        pipeline = null;
        (middleware ??= []).Add(configure);

        return this;
    }

    public abstract IPackageBuilder<TPackage> Clone();

    public abstract TPackage Create();

    public IPackageFactory<TPackage> Build() => new Factory(Create, BuildPipeline());

    [MemberNotNull(nameof(pipeline))]
    PackageDelegate<TPackage> BuildPipeline()
    {
        isLocked = true;

        if (this.pipeline is { })
        {
            return this.pipeline;
        }

        var factory = new PackageFactoryFeature(Clone());
        var pipeline = new PackageDelegate<TPackage>(factory.PipelineTerminator);

        if (middleware is not null)
        {
            for (var i = middleware.Count - 1; i >= 0; i--)
            {
                pipeline = middleware[i](pipeline);
            }
        }

        return this.pipeline = pipeline;
    }

    sealed class Factory : IPackageFactory<TPackage>
    {
        readonly Func<TPackage> package;
        readonly PackageDelegate<TPackage> pipeline;

        public Factory(Func<TPackage> package, PackageDelegate<TPackage> pipeline)
        {
            this.package = package;
            this.pipeline = pipeline;
        }

        public PackageDelegate<TPackage>? Template { get; set; }

        public IPackageFactory<TPackage> New() => new Factory(package, pipeline);

        public TPackage Create(IPackageInitializer initializer)
        {
            var package = this.package();

            initializer.Initialize(package);

            package.Features.Set<TemplateFeature>(new(Template));
            pipeline(package);
            package.Features.Set<TemplateFeature>(null);

            return package;
        }
    }

    sealed class PackageFactoryFeature : IPackageFactoryFeature<TPackage>
    {
        readonly IPackageBuilder<TPackage> builder;

        public PackageFactoryFeature(IPackageBuilder<TPackage> builder) => this.builder = builder;

        public IPackageBuilder<TPackage> Create() => builder.Clone();

        public void PipelineTerminator(TPackage package)
        {
            package.Features.Set<IPackageFactoryFeature<TPackage>>(this);

            if (package.Features.Get<TemplateFeature>() is { } feature)
            {
                feature.Initialize(package);
            }
        }
    }

    sealed class TemplateFeature
    {
        readonly PackageDelegate<TPackage>? initializer;

        public TemplateFeature(PackageDelegate<TPackage>? initializer) => this.initializer = initializer;

        public void Initialize(TPackage package) => initializer?.Invoke(package);
    }
}
