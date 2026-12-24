// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable disable

namespace OfficeOpenXml.Generator.Schematron;

/// <summary>
/// Syntax tree node
/// </summary>
public class SyntaxTreeNode
{
    readonly List<SyntaxTreeNode> children = [];

    public SyntaxTreeNode Parent { get; set; }

    public string Text { get; set; }

    public int Weight { get; set; }

    public SyntaxTreeNode()
    {
        Weight = 0;
    }

    public SyntaxTreeNode AppendChild(string text) => AppendChild(new SyntaxTreeNode
    {
        Text = text
    });

    public SyntaxTreeNode ReplaceChild(SyntaxTreeNode oldNode, SyntaxTreeNode newNode)
    {
        var index = children.IndexOf(oldNode);
        children.Insert(index, newNode);
        newNode.Parent = this;
        children.Remove(oldNode);

        return newNode;
    }

    public IEnumerable<SyntaxTreeNode> AppendChildren(IEnumerable<SyntaxTreeNode> nodes)
    {
        foreach (var node in nodes)
        {
            AppendChild(node);
        }

        return nodes;
    }

    public IEnumerable<SyntaxTreeNode> RemoveAll()
    {
        var result = new SyntaxTreeNode[children.Count];

        foreach (var child in children)
        {
            child.Parent = null;
        }

        children.CopyTo(result);
        children.Clear();

        return result;
    }

    public SyntaxTreeNode AppendChild(SyntaxTreeNode node)
    {
        children.Add(node);
        node.Parent = this;
        return node;
    }

    public SyntaxTreeNode RemoveChild(SyntaxTreeNode node)
    {
        children.Remove(node);
        node.Parent = null;
        return node;
    }

    public IEnumerable<SyntaxTreeNode> Children
    {
        get
        {
            foreach (var node in children)
            {
                yield return node;
            }
        }
    }
}
