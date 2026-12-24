// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Features;
using OfficeOpenXml.Packaging;

internal static class SavePackageExtensions
{
    public static void EnableSavePackage(this OpenXmlPackage package)
        => package.Features.EnableSavePackage();

    internal static IFeatureCollection EnableSavePackage(this IFeatureCollection features)
    {
        var feature = features.GetRequired<IPackageFeature>();

        // No need to enable saving if package is only read-only
        if (feature.Package.FileOpenAccess == FileAccess.Read)
        {
            return features;
        }

        var capabilities = feature.Capabilities;

        if (!capabilities.HasFlag(PackageCapabilities.Save) && capabilities.HasFlag(PackageCapabilities.Reload))
        {
            features.Set<IPackageFeature>(new SaveablePackage(feature));
        }

        return features;
    }

    sealed class SaveablePackage : DelegatingPackageFeature
    {
        public SaveablePackage(IPackageFeature package)
            : base(package)
        {
        }

        public override PackageCapabilities Capabilities => base.Capabilities | PackageCapabilities.Save;

        public override void Save() => Feature.Reload();
    }
}
