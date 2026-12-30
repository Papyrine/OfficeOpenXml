// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/// <summary>
/// Whether the package has relationships with the types of a strict document.
/// </summary>
sealed class StrictNamespaceFeature(OpenXmlPackage package)
{
    OpenXmlPackage? package = package;
    bool found;

    /// <summary>
    /// Gets whether there are any. Loads all parts first, because their relationships aren't known until then.
    /// </summary>
    public bool Found
    {
        get
        {
            EnsureAllPartsLoaded();

            return found;
        }
    }

    // Called while the parts are loaded, so it can't load them itself
    public void MarkFound() => found = true;

    // Loading the parts loads their relationships. Only the first call does anything.
    public void EnsureAllPartsLoaded()
    {
        if (this.package is { } package)
        {
            this.package = null;
            package.LoadAllParts();
        }
    }
}
