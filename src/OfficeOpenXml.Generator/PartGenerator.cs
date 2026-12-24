// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.CodeDom.Compiler;
using Microsoft.CodeAnalysis;
using OfficeOpenXml.Generator.Editor;
using OfficeOpenXml.Generator.Generators.Parts;

namespace OfficeOpenXml.Generator;

public static class PartGenerator
{
    public static void WritePartFiles(SourceProductionContext context, OpenXmlGeneratorServices? openXml)
    {
        if (openXml is null)
        {
            return;
        }

        var sb = new StringBuilder();
        var sw = new StringWriter(sb)
        {
            NewLine = "\n"
        };
        var writer = new IndentedTextWriter(sw);

        foreach (var part in openXml.DataSource.Parts.Concat(openXml.DataSource.Packages))
        {
            sb.Clear();

            writer.WriteFileHeader();
            writer.WritePart(openXml, part);

            context.AddSource($"Part_{part.Name}.g.cs", sb.ToString());
        }
    }
}
