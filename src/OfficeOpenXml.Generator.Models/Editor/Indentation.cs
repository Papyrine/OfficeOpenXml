// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.CodeDom.Compiler;

namespace OfficeOpenXml.Generator.Editor;

public readonly struct Indentation : IDisposable
{
    static readonly BlockOptions defaultOptions = new();

    readonly IndentedTextWriter writer;
    readonly BlockOptions options;

    public Indentation(IndentedTextWriter writer, BlockOptions? options = null)
    {
        this.writer = writer;
        this.writer.Indent++;
        this.options = options ?? defaultOptions;
    }

    public void Dispose()
    {
        writer.Indent--;

        if (options.AddNewLineBeforeClosing)
        {
            writer.WriteLine();
        }

        if (options.FinalText is not null)
        {
            writer.Write(options.FinalText);

            if (options.IncludeSemiColon)
            {
                writer.Write(";");
            }
        }

        if (options.IncludeTrailingNewline)
        {
            writer.WriteLine();
        }
    }
}
