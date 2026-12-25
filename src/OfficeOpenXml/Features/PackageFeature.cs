// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO.Packaging;

sealed class PackageFeature(Package package) : PackageFeatureBase, IPackageFeature
{
    protected override Package Package { get; } = package;
}
