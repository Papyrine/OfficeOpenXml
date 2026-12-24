// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Packaging;

sealed class PackagePartUriHelper : IPartUriFeature
{
    readonly PartUriHelper other;
    readonly IPackage package;

    public PackagePartUriHelper(IPackage package)
    {
        other = new();
        this.package = package;
    }

    public Uri CreatePartUri(string contentType, Uri parentUri, string targetPath, string targetName, string targetExt, bool forceUnique = true)
    {
        Uri partUri;

        do
        {
            partUri = other.CreatePartUri(contentType, parentUri, targetPath, targetName, targetExt, forceUnique);
        }
        while (package.PartExists(partUri));

        return partUri;
    }

    public Uri EnsureUniquePartUri(string contentType, Uri parentUri, Uri targetUri)
    {
        Uri partUri;

        do
        {
            partUri = other.EnsureUniquePartUri(contentType, parentUri, targetUri);
        }
        while (package.PartExists(partUri));

        return partUri;
    }

    public void ReserveUri(string contentType, Uri partUri) => other.ReserveUri(contentType, partUri);
}
