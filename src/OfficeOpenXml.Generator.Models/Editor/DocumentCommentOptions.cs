// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class DocumentCommentOptions
{
    Parameters? parameters;

    public Paragraphs? Summary { get; set; }

    public Paragraphs? Remarks { get; set; }

    public Parameters Parameters
    {
        get
        {
            if (parameters is null)
            {
                parameters = [];
            }

            return parameters;
        }

        set => parameters = value;
    }

    public string? Return { get; set; }

    public bool TrailingNewLine { get; set; } = true;

    public bool TrailingNewLineTabs { get; set; } = true;
}
