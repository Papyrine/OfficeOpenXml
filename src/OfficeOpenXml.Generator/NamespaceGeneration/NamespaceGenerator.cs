// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Collections.Immutable;
using Microsoft.CodeAnalysis;
using OfficeOpenXml.Generator.Models;

namespace OfficeOpenXml.Generator.NamespaceGeneration;

public static class NamespaceGenerator
{
    public static void WriteNamespaces(SourceProductionContext context, ImmutableArray<NamespaceInfo> namespaces)
    {
        if (namespaces.IsDefaultOrEmpty)
        {
            return;
        }

        context.AddSource("Namespaces.g.cs", namespaces.Generate());
    }
}
