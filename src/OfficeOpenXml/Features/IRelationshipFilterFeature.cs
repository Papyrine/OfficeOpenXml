// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

interface IRelationshipFilterFeature
{
    void AddFilter(Action<PackageRelationshipBuilder> action);

    /// <summary>
    /// Adds an action that is called with the target of each relationship before it is created. When it throws,
    /// nothing is added.
    /// </summary>
    void AddCreating(Action<Uri> action);

    /// <summary>
    /// Adds an action that is called for each relationship that is created, after it has been added.
    /// </summary>
    void AddCreated(Action<PackageRelationshipBuilder> action);

    /// <summary>
    /// Adds an action that is called with the URI of a part, or of the package, before its relationships are
    /// read, added to or removed from. That is when the package may read the part that holds them.
    /// </summary>
    void AddReading(Action<Uri> action);

    /// <summary>
    /// Writes the relationships that were added or removed since they were read to their parts. Until then,
    /// the package replaces what is written to such a part when it is saved or closed.
    /// </summary>
    void WriteChangedRelationships();
}
