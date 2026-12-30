// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// A feature to access the current package part.
/// </summary>
sealed class PackagePartFeature(IPackagePart part)
{
    /// <summary>
    /// Gets the current package part.
    /// </summary>
    public IPackagePart Part { get; } = part;
}
