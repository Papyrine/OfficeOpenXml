// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

class DocumentCommentOptions
{
    public Paragraphs? Summary { get; init; }

    /// <summary>
    /// Whether a summary of one paragraph is written on one line, with its tags.
    /// </summary>
    public bool SummaryOnOneLine { get; init; }

    public Paragraphs? Remarks { get; init; }

    public Parameters Parameters
    {
        get => field ??= [];
        init;
    }

    public string? Return { get; init; }

    public bool TrailingNewLine { get; init; } = true;

    public bool TrailingNewLineTabs { get; init; } = true;
}
