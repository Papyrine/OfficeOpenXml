// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO.Packaging;
using DocumentFormat.OpenXml.Features;

namespace DocumentFormat.OpenXml.Packaging;

internal sealed class PackageFeature : PackageFeatureBase, IPackageFeature
{
    public PackageFeature(Package package) => Package = package;

    protected override Package Package { get; }
}
