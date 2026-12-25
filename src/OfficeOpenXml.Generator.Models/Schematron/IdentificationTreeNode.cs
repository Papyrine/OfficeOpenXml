// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable disable

class IdentificationTreeNode(string text)
{
    public string Text { get; set; } = text;

    public List<IdentificationTreeNode> Children { get; set; } = [];

    public string Category { get; set; }

    public IdentificationTreeNode GetChildByText(string text)
    {
        var nodes = Children
            .Where(c => c.Text == text.Trim())
            .ToList();

        if (!nodes.Any())
        {
            return null;
        }

        Debug.Assert(nodes.Count() == 1);

        return nodes.First();
    }
}
