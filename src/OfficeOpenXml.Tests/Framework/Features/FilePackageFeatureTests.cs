// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Features.Tests;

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

    [Test]
    public async Task DisposeAfterReopeningFailed()
    {
        // Arrange
        var path = Path.GetTempFileName();
        using (WordprocessingDocument.Create(path, WordprocessingDocumentType.Document))
        {
        }

        var feature = new FilePackageFeature(path, PackageOpenMode.ReadWrite);

        // CreateNew doesn't open a file that exists, so the old stream is closed and there is no new one
        Assert.ThrowsExactly<IOException>(() => feature.Reload(FileMode.CreateNew, FileAccess.ReadWrite));

        // Act
        feature.Dispose();

        // Assert
        File.Delete(path);
        await Assert.That(File.Exists(path)).IsFalse();
    }
}
