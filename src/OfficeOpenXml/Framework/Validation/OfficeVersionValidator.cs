// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <param name="officeVersion">
/// The Office version where this class or property is available.
/// If there is more than one version, use bitwise OR to specify multiple versions.
/// </param>
class OfficeVersionValidator(FileFormatVersions officeVersion) : IValidator
{
    /// <summary>
    /// Gets the Office version of the available property.
    /// </summary>
    public FileFormatVersions OfficeVersion { get; } = officeVersion;

    public void Validate(ValidationContext context)
    {
        var current = context.Stack.Current;

        if (current is null)
        {
            return;
        }

        if (!context.FileFormat.AtLeast(OfficeVersion) && current.Property is not null && current.Value?.HasValue == true && !context.McContext.IsIgnorableNs(current.Property.QName.Namespace))
        {
            context.CreateError(
                id: "Sch_UndeclaredAttribute",
                description: SR.Format(ValidationResources.Sch_UndeclaredAttribute, current.Property.QName),
                errorType: ValidationErrorType.Schema);
        }
    }
}
