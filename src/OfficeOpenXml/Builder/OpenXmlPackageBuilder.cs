// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// Builds the pipeline that initializes a <typeparamref name="TPackage"/>.
/// </summary>
/// <typeparam name="TPackage">Type of the <see cref="OpenXmlPackage"/>.</typeparam>
abstract class OpenXmlPackageBuilder<TPackage>
    where TPackage : OpenXmlPackage
{
    PackageDelegate<TPackage>? pipeline;
    bool isLocked;
    List<Func<PackageDelegate<TPackage>, PackageDelegate<TPackage>>>? middleware;

    internal OpenXmlPackageBuilder(OpenXmlPackageBuilder<TPackage>? parent)
    {
        if (parent is not null)
        {
            pipeline = parent.pipeline;

            if (parent.middleware is not null)
            {
                middleware = [.. parent.middleware];
            }
        }
    }

    /// <summary>
    /// Adds middleware to the builder.
    /// </summary>
    public OpenXmlPackageBuilder<TPackage> Use(Func<PackageDelegate<TPackage>, PackageDelegate<TPackage>> configure)
    {
        if (isLocked)
        {
            throw new InvalidOperationException("Middleware cannot be added after pipeline has been built. Call `.Clone()` to create a copy that can be added to.");
        }

        // Any potentially stored pipeline from previous builders are no longer valid as we have added a new middleware
        pipeline = null;
        (middleware ??= []).Add(configure);

        return this;
    }

    /// <summary>
    /// Adds middleware that decides when the rest of the pipeline runs.
    /// </summary>
    public OpenXmlPackageBuilder<TPackage> Use(Action<TPackage, PackageDelegate<TPackage>> middleware)
        => Use(next => _ => middleware(_, next));

    /// <summary>
    /// Adds an action that runs before the rest of the pipeline.
    /// </summary>
    public OpenXmlPackageBuilder<TPackage> Use(PackageDelegate<TPackage> action)
        => Use((package, next) =>
        {
            action(package);
            next(package);
        });

    public OpenXmlPackageBuilder<TPackage> UseSettings(OpenSettings settings)
        => Use(_ => _.OpenSettings = settings);

    public OpenXmlPackageBuilder<TPackage> UseDefaultBehaviorAndLockBuilder()
    {
        Use((package, next) =>
        {
            StrictNamespaceFeature.Add(package);
            package.IgnoreRelationship("http://schemas.microsoft.com/office/2006/relationships/recovered");

            next(package);

            ValidateSettings(package);

            var compatLevel = package.OpenSettings.CompatibilityLevel;

            if (compatLevel >= CompatibilityLevel.Version_3_0)
            {
                package.Features.EnableSavePackage();
                package.Features.EnableUriHandling();
            }

            if (compatLevel == CompatibilityLevel.Version_2_20)
            {
                package.RejectReplacedTargets();

                // Before v3.0, all parts were eagerly loaded
                package.LoadAllParts();
            }
        });

        // Eagerly build
        _ = Build();

        return this;
    }

    static void ValidateSettings(OpenXmlPackage package)
    {
        var settings = package.OpenSettings.MarkupCompatibilityProcessSettings;

        if (settings.ProcessMode != MarkupCompatibilityProcessMode.NoProcess &&
            !settings.TargetFileFormatVersions.Any())
        {
            throw new ArgumentException(ExceptionMessages.InvalidMCMode);
        }
    }

    /// <summary>
    /// Creates a copy of the builder that has the same middleware, and that more can be added to.
    /// </summary>
    public abstract OpenXmlPackageBuilder<TPackage> Clone();

    public abstract TPackage Create();

    /// <summary>
    /// Builds the pipeline, or takes the one that was already built if no middleware was added since.
    /// </summary>
    public PackageFactory<TPackage> Build() => new(Create, BuildPipeline());

    [MemberNotNull(nameof(pipeline))]
    PackageDelegate<TPackage> BuildPipeline()
    {
        isLocked = true;

        if (this.pipeline is { })
        {
            return this.pipeline;
        }

        var factory = new PackageFactoryFeature<TPackage>(Clone());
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
}
