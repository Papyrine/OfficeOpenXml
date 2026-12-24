// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;

internal interface IElementMetadataFactoryFeature
{
    public IElementMetadata GetMetadata(OpenXmlElement element);
}
