// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Packaging;

sealed class PackagePartFeature(IPackagePart part) : IPackagePartFeature
{
    public IPackagePart Part { get; } = part;
}
