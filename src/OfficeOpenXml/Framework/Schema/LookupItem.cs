// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

[DebuggerDisplay("[{Type}] - {Path}")]
readonly record struct LookupItem(OpenXmlSchemaType Type, ParticlePath Path);
