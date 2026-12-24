// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System.IO;
using DocumentFormat.OpenXml.Builder;

namespace DocumentFormat.OpenXml.Features.Tests;

public class FilePackageFeatureTests
{
    [Test]
    public async Task OpenInvalidFileFailsGracefully()
    {
        // Arrange
        var path = Path.GetTempFileName();
        File.WriteAllText(path, "This is not a valid document");

        // Act
        Assert.ThrowsExactly<FileFormatException>(() => new FilePackageFeature(path, PackageOpenMode.Read));

        // Assert
        using var reopened = File.Open(path, FileMode.Open, FileAccess.Read);
        await Assert.That(reopened).IsNotNull();
    }
}
