// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// Static class to hold extension methods for OpenXmlElement.
/// </summary>
static class OpenXmlElementMCExtensionMethods
{
    internal static OpenXmlElement? GetFirstChildMc(this OpenXmlElement parent, MCContext mcContext, FileFormatVersions format)
    {
        var child = parent.GetFirstNonMiscElementChild();
        return GetChildMc(child, mcContext, format);
    }

    internal static OpenXmlElement? GetNextChildMc(this OpenXmlElement parent, OpenXmlElement child, MCContext mcContext, FileFormatVersions format)
    {
        while (true)
        {
            var next = child.GetNextNonMiscElementSibling();
            var mcTier = child.Parent;

            if (next is not null || mcTier == parent)
            {
                return GetChildMc(next, mcContext, format);
            }

            // the child must be under element in ProcessContent or ACB
            if (mcTier is AlternateContentChoice or AlternateContentFallback)
            {
                mcTier = mcTier.Parent;
            }

            // there is no more next sibling in this level, then try to find the next sibling of the up level.
            child = mcTier!;
        }
    }

    /// <summary>
    /// Gets the next child (skip all MC elements (skip ACB layer, skip Ignorable element.)).
    /// </summary>
    /// <param name="child">The child element to be tested.</param>
    /// <param name="mcContext">Markup Compatibility context.</param>
    /// <param name="format">Targeting file format (Office2007 or Office201).</param>
    /// <returns>The logic child (when we apply a MC preprocessor).</returns>
    static OpenXmlElement? GetChildMc(OpenXmlElement? child, MCContext mcContext, FileFormatVersions format)
    {
        // Use stack to cache the next siblings in different levels. Nearly every child is returned without it.
        Stack<OpenXmlElement?>? nextSiblings = null;

        while (child is not null)
        {
            var acb = child as AlternateContent;
            if (acb is null && child.IsInVersion(format))
            {
                return child;
            }

            mcContext.PushMCAttributes2(child);

            if (acb is not null)
            {
                (nextSiblings ??= new()).Push(child.GetNextNonMiscElementSibling());
                var select = mcContext.GetContentFromACBlock(acb, format);
                if (select is not null)
                {
                    child = select.GetFirstNonMiscElementChild();
                }
                else
                {
                    // The ACB has no children elements.
                    // case like: <acb/> <acb><choice/><fallback/></acb>
                    child = null;
                }
            }
            else
            {
                // Ignorable element, skip it
                if (mcContext.IsIgnorableNs(child.QName.Namespace))
                {
                    // Any element marked with ProcessContent should be an Ignorable Element
                    if (mcContext.IsProcessContent(child))
                    {
                        (nextSiblings ??= new()).Push(child.GetNextNonMiscElementSibling());

                        child = child.GetFirstNonMiscElementChild();
                    }
                    else
                    {
                        child = child.GetNextNonMiscElementSibling();
                    }
                }
                else
                {
                    mcContext.PopMCAttributes2();
                    return child;
                }
            }

            mcContext.PopMCAttributes2();

            while (child is null && nextSiblings?.Count > 0)
            {
                child = nextSiblings.Pop();
            }
        }

        // child is null.
        return child;
    }
}
