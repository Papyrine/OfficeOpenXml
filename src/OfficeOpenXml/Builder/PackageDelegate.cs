// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// A delegate for initializing a package.
/// </summary>
delegate void PackageDelegate<in TPackage>(TPackage package);
