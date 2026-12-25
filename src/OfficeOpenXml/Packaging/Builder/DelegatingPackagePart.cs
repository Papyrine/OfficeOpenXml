// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Packaging;

abstract class DelegatingPackagePart(IPackage package, IPackagePart part) : IPackagePart
{
    public IPackagePart OriginalPart { get; } = part;

    public IPackage Package { get; } = package;

    public virtual Uri Uri => OriginalPart.Uri;

    public virtual string ContentType => OriginalPart.ContentType;

    public virtual IRelationshipCollection Relationships => OriginalPart.Relationships;

    public virtual Stream GetStream(FileMode open, FileAccess write)
        => OriginalPart.GetStream(open, write);
}
