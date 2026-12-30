// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// The builder that a package was opened with, for opening a clone of it.
/// </summary>
sealed class PackageFactoryFeature<TPackage>(OpenXmlPackageBuilder<TPackage> builder)
    where TPackage : OpenXmlPackage
{
    public OpenXmlPackageBuilder<TPackage> Create() => builder.Clone();

    /// <summary>
    /// The end of the pipeline.
    /// </summary>
    public void PipelineTerminator(TPackage package)
    {
        package.Features.Set(this);

        if (package.Features.Get<PackageFactory<TPackage>.TemplateFeature>() is { } feature)
        {
            feature.Initialize(package);
        }
    }
}
