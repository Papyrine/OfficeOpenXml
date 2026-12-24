// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Features;

/// <summary>
/// Extensions for using <see cref="IDisposableFeature"/>
/// </summary>
public static class DisposableFeatureExtensions
{
    /// <summary>
    /// Register a disposable for dispose.
    /// </summary>
    public static void Register(this IDisposableFeature feature, IDisposable disposable)
    {
        ArgumentNullException.ThrowIfNull(feature);
        ArgumentNullException.ThrowIfNull(disposable);

        feature.Register(disposable.Dispose);
    }
}
