// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Features;

namespace OfficeOpenXml.Experimental;

/// <summary>
/// Extensions to retrieve package details.
/// </summary>
[Experimental(ExperimentalApis.IPackage, UrlFormat = ExperimentalApis.UrlFormat)]
[Obsolete(ExperimentalApis.Message, DiagnosticId = ExperimentalApis.IPackage, UrlFormat = ExperimentalApis.UrlFormat)]
public static class PackageExtensions
{
    /// <summary>
    /// Gets the current <see cref="IPackage"/> for the <paramref name="package"/>.
    /// </summary>
    /// <param name="package">Current package.</param>
    /// <returns>The underlying <see cref="IPackage"/>.</returns>
    public static IPackage GetPackage(this OpenXmlPackage package) => package.Features.GetRequired<IPackageFeature>().Package;
}
