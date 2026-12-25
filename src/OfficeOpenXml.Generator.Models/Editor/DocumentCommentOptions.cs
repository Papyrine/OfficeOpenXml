// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class DocumentCommentOptions
{
    public Paragraphs? Summary { get; set; }

    public Paragraphs? Remarks { get; set; }

    public Parameters Parameters
    {
        get => field ??= [];
        set;
    }

    public string? Return { get; set; }

    public bool TrailingNewLine { get; set; } = true;

    public bool TrailingNewLineTabs { get; set; } = true;
}
