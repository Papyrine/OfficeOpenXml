// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Features;

static class WriteableStreamExtensions
{
    const int defaultBufferSize = 4096;

    /// <summary>
    /// Attempts to replace the underlying stream so that we can modify it even in readonly situations via a copy
    /// </summary>
    public static bool EnableWriteableStream(this IFeatureCollection features) =>
        features.Get<IPackageStreamFeature>() is {Stream.CanWrite: false} &&
        features.UseCopyOfStream();

    /// <summary>
    /// Attempts to replace the underlying stream with a copy of it, whether it can be written to or not.
    /// What is written from then on doesn't reach the stream that the package was opened on.
    /// </summary>
    public static bool UseCopyOfStream(this IFeatureCollection features)
    {
        if (features.Get<IPackageStreamFeature>() is {Stream.CanSeek: true} feature &&
            features.Get<IPackageFeature>() is { } packageFeature &&
            packageFeature.Capabilities.HasFlag(PackageCapabilities.Reload))
        {
            var tempStream = new FileStream(Path.GetTempFileName(), FileMode.Create, FileAccess.ReadWrite, FileShare.None, defaultBufferSize, FileOptions.DeleteOnClose);

            feature.Stream.Position = 0;
            feature.Stream.CopyTo(tempStream);

            tempStream.Position = 0;

            // IPackageStreamFeature will take ownership of the stream it is supplied. Since it has DeleteOnClose, it will be deleted
            // when the package is closed.
            feature.Stream = tempStream;

            return true;
        }

        return false;
    }
}
