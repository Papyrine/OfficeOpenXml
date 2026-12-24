// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Collections.Immutable;
using Microsoft.CodeAnalysis;
using OfficeOpenXml.Generator.Models;

namespace OfficeOpenXml.Generator.NamespaceGeneration;

public static class NamespaceGenerator
{
    static readonly DiagnosticDescriptor malformedDataFileDescriptor = new("OOX3000", "Malformed data file", "Failed to load data file", "Data", DiagnosticSeverity.Error, isEnabledByDefault: true);

    public static void WriteNamespaces(SourceProductionContext context, ImmutableArray<NamespaceInfo> namespaces)
    {
        if (namespaces.IsDefaultOrEmpty)
        {
            return;
        }

        try
        {
            context.AddSource("Namespaces.g.cs", namespaces.Generate());
        }
        catch (Exception)
        {
            context.ReportDiagnostic(Diagnostic.Create(malformedDataFileDescriptor, location: null));
        }
    }
}
