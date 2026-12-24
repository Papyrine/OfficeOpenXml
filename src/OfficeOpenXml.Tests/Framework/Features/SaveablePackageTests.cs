// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System.IO;
using DocumentFormat.OpenXml.Features;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Packaging.Builder;
using NSubstitute;

namespace DocumentFormat.OpenXml.Framework.Tests.Features;

public class SaveablePackageTests
{
    [Arguments((int)PackageCapabilities.Save, FileAccess.Read, false)]
    [Arguments((int)PackageCapabilities.Save, FileAccess.ReadWrite, false)]
    [Arguments((int)PackageCapabilities.Reload, FileAccess.Read, false)]
    [Arguments((int)PackageCapabilities.Reload, FileAccess.ReadWrite, true)]
    [Arguments((int)PackageCapabilities.Save | (int)PackageCapabilities.Reload, FileAccess.Read, false)]
    [Arguments((int)PackageCapabilities.Save | (int)PackageCapabilities.Reload, FileAccess.ReadWrite, false)]
    [Test]
    public async Task RequiredCapabilityCheck(int intCapabilities, FileAccess access, bool shouldUpdate)
    {
        // Arrange
        var capabilities = (PackageCapabilities)intCapabilities;
        var features = new FeatureCollection();

        var package = Substitute.For<IPackage>();
        package.FileOpenAccess.Returns(access);

        var feature = Substitute.For<IPackageFeature>();
        feature.Capabilities.Returns(capabilities);
        feature.Package.Returns(package);

        features.Set(feature);

        // Act
        var updatedFeatures = features.EnableSavePackage();

        // Assert
        var updatedFeature = features.GetRequired<IPackageFeature>();
        await Assert.That(updatedFeatures).IsSameReferenceAs(features);

        if (shouldUpdate)
        {
            await Assert.That(capabilities | PackageCapabilities.Save).IsEqualTo(updatedFeature.Capabilities);
            await Assert.That(updatedFeature).IsNotSameReferenceAs(feature);
        }
        else
        {
            await Assert.That(updatedFeature).IsSameReferenceAs(feature);
        }
    }

    [Test]
    public async Task SaveCallsReload()
    {
        // Arrange
        var features = new FeatureCollection();

        var feature = Substitute.For<IPackageFeature>();
        feature.Capabilities.Returns(PackageCapabilities.Reload);
        features.Set(feature);

        // Act
        features.EnableSavePackage();
        var updatedFeature = features.GetRequired<IPackageFeature>();
        updatedFeature.Package.Save();

        // Assert
        feature.Received(1).Reload();
        await Assert.That(updatedFeature.Capabilities).IsEqualTo(PackageCapabilities.Reload | PackageCapabilities.Save);
    }
}
