// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Editor;

public struct Delimiter(IndentedTextWriter writer, string separator, int newLineCount = 0)
{
    public int Count { get; private set; }

    public void AddDelimiter()
    {
        if (Count > 0)
        {
            writer.Write(separator);
            if (newLineCount > 0)
            {
                for (var i = 0; i < newLineCount - 1; i++)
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
