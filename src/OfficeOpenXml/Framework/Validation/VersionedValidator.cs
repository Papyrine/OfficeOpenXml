// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;

abstract class VersionedValidator : IValidator
{
    FileFormatVersions? version;
    FileFormatVersions? initialVersion;

    public FileFormatVersions Version
    {
        get => version.GetValueOrDefault();
        set => version = value;
    }

    public FileFormatVersions InitialVersion
    {
        get => initialVersion.GetValueOrDefault();
        set => initialVersion = value;
    }

    public void Validate(ValidationContext context)
    {
        if (IsValid(context.FileFormat))
        {
            ValidateVersion(context);
        }
    }

    bool IsValid(FileFormatVersions version)
    {
        if (initialVersion.HasValue)
        {
            return version.AtLeast(initialVersion.Value);
        }
        else if (this.version.HasValue)
        {
            return this.version.Value == version;
        }
        else
        {
            return true;
        }
    }

    protected abstract void ValidateVersion(ValidationContext context);
}
