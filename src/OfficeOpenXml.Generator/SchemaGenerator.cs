// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using Microsoft.CodeAnalysis;
using OfficeOpenXml.Generator.Editor;
using OfficeOpenXml.Generator.Generators.Elements;
using OfficeOpenXml.Generator.Models;

namespace OfficeOpenXml.Generator;

public static class SchemaGenerator
{
    public static void WriteSchemaFiles(SourceProductionContext context, OpenXmlGeneratorServices openXml, SchemaNamespace namespaces)
    {
        var sw = new StringWriter
        {
            NewLine = "\n"
        };
        var writer = new IndentedTextWriter(sw);

        writer.WriteFileHeader();

        // The header turns off all warnings. With this one, a cref that doesn't find its class fails a Release build
        writer.WriteLine("#pragma warning restore CS1574");
        writer.WriteLine();

        if (writer.GetDataModelSyntax(openXml, namespaces))
        {
            context.AddSource(GetPath(namespaces.TargetNamespace) + ".g.cs", sw.ToString());
        }
    }

    static string GetPath(string ns)
    {
        var sb = new StringBuilder(ns);

        sb.Replace("http://", string.Empty);
        sb.Replace("urn:", string.Empty);
        sb.Replace('/', '_');
        sb.Replace('.', '_');
        sb.Replace(':', '_');

        return sb.ToString();
    }
}
