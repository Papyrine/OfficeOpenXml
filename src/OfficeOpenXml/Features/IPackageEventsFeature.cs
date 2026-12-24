// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Packaging;

namespace OfficeOpenXml.Features
{
    /// <summary>
    /// A feature to track events around the package.
    /// </summary>
    public interface IPackageEventsFeature : IFeatureEvent<OpenXmlPackage>
    {
    }
}
