// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

public class FilePackageFeatureTests
{
    [Test]
    public async Task OpenInvalidFileFailsGracefully()
    {
        // Arrange
        using var file = new TempFile();
        File.WriteAllText(file, "This is not a valid document");

        // Act
        Assert.ThrowsExactly<FileFormatException>(() => new FilePackageFeature(file, PackageOpenMode.Read));

        // Assert
        using var reopened = File.Open(file, FileMode.Open, FileAccess.Read);
        await Assert.That(reopened).IsNotNull();
    }

    [Test]
    public async Task DisposeAfterReopeningFailed()
    {
        // Arrange
        using var file = new TempFile(".docx");
        using (WordprocessingDocument.Create(file, WordprocessingDocumentType.Document))
        {
        }

        var feature = new FilePackageFeature(file, PackageOpenMode.ReadWrite);

        // CreateNew doesn't open a file that exists, so the old stream is closed and there is no new one
        Assert.ThrowsExactly<IOException>(() => feature.Reload(FileMode.CreateNew, FileAccess.ReadWrite));

        // Act
        feature.Dispose();

        // Assert
        File.Delete(file);
        await Assert.That(File.Exists(file)).IsFalse();
    }
}
