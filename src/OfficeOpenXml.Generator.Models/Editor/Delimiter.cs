// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.CodeDom.Compiler;

namespace OfficeOpenXml.Generator.Editor;

public struct Delimiter
{
    readonly IndentedTextWriter writer;
    readonly int newLineCount;
    readonly string separator;

    public Delimiter(IndentedTextWriter writer, string separator, int newLineCount = 0)
    {
        this.writer = writer;
        this.newLineCount = newLineCount;
        this.separator = separator;
        Count = 0;
    }

    public int Count { get; private set; }

    public void AddDelimiter()
    {
        if (Count > 0)
        {
            writer.Write(separator);
            if (newLineCount > 0)
            {
                for (int i = 0; i < newLineCount - 1; i++)
                {
                    writer.WriteLineNoTabs();
                }

                writer.WriteLine();
            }
            else
            {
                writer.Write(" ");
            }
        }

        Count++;
    }
}
