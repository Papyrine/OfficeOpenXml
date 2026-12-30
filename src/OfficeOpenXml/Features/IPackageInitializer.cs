// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// An initializer for a package.
/// </summary>
interface IPackageInitializer
{
    /// <summary>
    /// Initializes a package.
    /// </summary>
    /// <param name="package">Package to initialize.</param>
    void Initialize(OpenXmlPackage package);
}
