// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Features;

namespace OfficeOpenXml;

/// <summary>
/// Represents an implementation of <see cref="OpenXmlPartReader"/> that is aware of the strongly typed classes for a <see cref="Wordprocessing"/>.
/// </summary>
/// <param name="partStream">The stream of the part contents.</param>
/// <param name="options">Options for how to read the part stream.</param>
public sealed class WordprocessingDocumentPartReader(Stream partStream, OpenXmlPartReaderOptions options = default) :
    OpenXmlPartReader(partStream, features, options)
{
    static readonly IFeatureCollection features = new WordprocessingDocument().Features;
}
