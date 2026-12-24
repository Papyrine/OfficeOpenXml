// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Packaging;

/// <summary>
/// Defines CustomUiPart. The CustomUiPart served as the base class of RibbonExtensibilityPart and QuickAccessToolbarCustomizationsPart.
/// </summary>
public abstract partial class CustomUIPart : OpenXmlPart
{
    [DebuggerBrowsable(DebuggerBrowsableState.Never)]
    Office.CustomUI.CustomUI? rootEle;

    /// <inheritdoc/>
    private protected override OpenXmlPartRootElement? InternalRootElement
    {
        get => rootEle;

        set => rootEle = value as Office.CustomUI.CustomUI;
    }

    /// <inheritdoc/>
    internal override OpenXmlPartRootElement? PartRootElement => CustomUI;

    /// <summary>
    /// Gets or sets the root element of this part.
    /// </summary>
    public Office.CustomUI.CustomUI? CustomUI
    {
        get
        {
            if (rootEle is null)
            {
                LoadDomTree<Office.CustomUI.CustomUI>();
            }

            return rootEle;
        }

        set
        {
            ArgumentNullException.ThrowIfNull(value);

            SetDomTree(value);
        }
    }
}
