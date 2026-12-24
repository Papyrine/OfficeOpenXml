// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace DocumentFormat.OpenXml.Generator;

public readonly record struct OpenXmlGeneratorContext(OpenXmlGeneratorServices Services, IDictionary<string, string> Properties);
