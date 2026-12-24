// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Diagnostics.CodeAnalysis;
using DocumentFormat.OpenXml.Packaging;

namespace DocumentFormat.OpenXml.Features;

/// <summary>
/// An initializer for a package.
/// </summary>
[Experimental(ExperimentalApis.PackageBuilder, UrlFormat = ExperimentalApis.UrlFormat)]
[Obsolete(ExperimentalApis.Message, DiagnosticId = ExperimentalApis.PackageBuilder, UrlFormat = ExperimentalApis.UrlFormat)]
internal interface IPackageInitializer
{
    /// <summary>
    /// Initializes a package.
    /// </summary>
    /// <param name="package">Package to initialize.</param>
    void Initialize(OpenXmlPackage package);
}
