// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Packaging;

/// <summary>
/// Represents a media (Audio, Video) data part in the document.
/// </summary>
public class MediaDataPart : DataPart
{
    const string defaultTargetPart = "media";
    const string defaultTargetName = "mediadata";
    const string defaultTargetExt = ".bin";

    internal MediaDataPart(OpenXmlPackage openXmlPackage, IPackagePart packagePart)
        : base(openXmlPackage, packagePart)
    {
    }

    internal MediaDataPart(OpenXmlPackage openXmlPackage, string contentType, string? extension)
        : base(openXmlPackage, contentType, extension)
    {
    }

    internal MediaDataPart(OpenXmlPackage openXmlPackage, MediaDataPartType mediaDataPartType)
        : base(openXmlPackage, mediaDataPartType)
    {
    }

    internal MediaDataPart(OpenXmlPackage openXmlPackage, string contentType, Uri partUri)
        : base(openXmlPackage, contentType, partUri)
    {
    }

    /// <inheritdoc/>
    internal override string TargetPath => defaultTargetPart;

    /// <inheritdoc/>
    internal override string TargetName => defaultTargetName;

    /// <inheritdoc/>
    internal override string TargetFileExtension => defaultTargetExt;
}
