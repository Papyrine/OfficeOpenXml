// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Generator.Schematron;

/// <summary>
/// Class for category identification
/// </summary>
public static class CategoryIdentifier
{
    static readonly IdentificationTreeNode root = new(string.Empty);

    static CategoryIdentifier() =>
        Initialize();

    /// <summary>
    /// Identify category of specified SchematronData
    /// </summary>
    public static string Identify(SyntaxTree tree)
    {
        var cur = root;
        foreach (var node in tree.PreorderTraverse())
        {
            // leaf element is not a keyword
            if (node.Children.Any())
            {
                cur = cur.GetChildByText(node.Text) ??
                      throw new InvalidOperationException($"No category of schematron rules has '{node.Text}' here.");
            }
        }

        return cur.Category ??
               throw new InvalidOperationException($"The schematron rule ends at '{cur.Text}', which doesn't complete any category.");
    }

    static void Initialize()
    {
        // root.Category = "1.1";

        // Category modality is composed by a keywords sequence.
        // Only operator and function name are treated as keyword in schematron.
        // Single category may have multiple modalities due to optional parameters.
        AddCategoryModality("1.1", ["@"], -1, -1);

        AddCategoryModality("1.2", ["fn:matches", "@"], -1, -1);

        AddCategoryModality("1.3", [">=", "@"], -1, -1);
        AddCategoryModality("1.3", ["<=", "@"], -1, -1);
        AddCategoryModality("1.3", [">", "@"], -1, -1);
        AddCategoryModality("1.3", ["<", "@"], -1, -1);
        AddCategoryModality("1.3", ["and", ">=", "@", "<=", "@"], -1, -1);
        AddCategoryModality("1.3", ["and", ">", "@", "<", "@"], -1, -1);
        AddCategoryModality("1.3", ["and", ">=", "@", "<", "@"], -1, -1);
        AddCategoryModality("1.3", ["and", ">", "@", "<=", "@"], -1, -1);

        AddCategoryModality("1.4", ["=", "@"], -1, -1);
        AddCategoryModality("1.4", ["or", "=", "@", "=", "@"], 0, 2);

        AddCategoryModality("1.10", ["!=", "@"], -1, -1);
        AddCategoryModality("1.10", ["and", "!=", "@", "!=", "@"], 0, 2);

        AddCategoryModality("1.12", ["=", "fn:string-length", "@"], -1, -1);
        AddCategoryModality("1.12", [">=", "fn:string-length", "@"], -1, -1);
        AddCategoryModality("1.12", ["<=", "fn:string-length", "@"], -1, -1);
        AddCategoryModality("1.12", ["and", ">=", "fn:string-length", "@", "<=", "fn:string-length", "@"], -1, -1);

        AddCategoryModality("1.14", ["and", "@", "=", "@"], -1, -1);
        AddCategoryModality("1.14", ["and", "@", "or", "=", "@", "=", "@"], 2, 4);

        AddCategoryModality("1.15", ["and", "@", "!=", "@"], -1, -1);
        AddCategoryModality("1.15", ["and", "@", "and", "!=", "@", "!=", "@"], 2, 4);

        AddCategoryModality("1.16", ["and", "@", "@"], -1, -1);
        AddCategoryModality("1.16", ["or", "and", "@", "@", "and", "@", "@"], 0, 3);

        AddCategoryModality("1.17", ["<", "@", "@"], -1, -1);
        AddCategoryModality("1.17", ["<=", "@", "@"], -1, -1);

        AddCategoryModality("1.18", ["or", "and", "@", "=", "@", "!=", "@"], -1, -1);
        AddCategoryModality("1.18", ["or", "and", "@", "or", "=", "@", "=", "@", "and", "!=", "@", "!=", "@"], 3, 5, 8, 10);

        AddCategoryModality("1.19", ["or", "and", "=", "@", "=", "@", "!=", "@"], -1, -1);
        AddCategoryModality("1.19", ["or", "and", "=", "@", "or", "=", "@", "=", "@", "and", "!=", "@", "!=", "@"], 4, 6, 9, 11);
        AddCategoryModality("1.19", ["or", "and", "or", "=", "@", "=", "@", "or", "=", "@", "=", "@", "and", "!=", "@", "!=", "@"], 2, 4, 7, 9, 12, 14);
        AddCategoryModality("1.19", ["or", "and", "or", "=", "@", "=", "@", "=", "@", "!=", "@"], 2, 2, 7, 8);

        AddCategoryModality("2.1", ["[]", "//", "fn:document", "=", "@", "/@"], -1, -1);

        AddCategoryModality("2.2", ["=", "/@", "[]", "//", "fn:document", "=", "@", "/@"], -1, -1);

        AddCategoryModality("2.3", ["=", "fn:count", "fn:distinct-values", "//", "/@", "fn:count", "//", "/@"], -1, -1);
        AddCategoryModality("2.3", ["=", "fn:count", "fn:distinct-values", "fn:lower-case", "//", "/@", "fn:count", "fn:lower-case", "//", "/@"], -1, -1);
        AddCategoryModality("2.3", ["=", "fn:count", "fn:distinct-values", "//", "ancestor::", "/@", "fn:count", "//", "ancestor::", "/@"], -1, -1);
        AddCategoryModality("2.3", ["=", "fn:count", "fn:distinct-values", "fn:lower-case", "//", "ancestor::", "/@", "fn:count", "fn:lower-case", "//", "ancestor::", "/@"], -1, -1);

        AddCategoryModality("3.1", ["fn:Index-of", "//", "fn:document", "/@", "@"], -1, -1);

        AddCategoryModality("3.2", ["<", "@", "+", "fn:count", "//", "fn:document"], -1, -1);

        AddCategoryModality("3.3", ["=", "fn:count", "fn:distinct-values", "//", "fn:document", "/@", "fn:count", "//", "fn:document", "/@"], -1, -1);
        AddCategoryModality("3.3", ["=", "fn:count", "fn:distinct-values", "fn:lower-case", "//", "fn:document", "/@", "fn:count", "fn:lower-case", "//", "fn:document", "/@"], -1, -1);

        // todo: add more category modalities here.
    }

    static void AddCategoryModality(string category, string[] keywords, params int[] rings)
    {
        if (rings.Length % 2 != 0)
        {
            throw new ArgumentException();
        }

        var ringStarts = new List<int>();
        var ringEnds = new List<int>();
        for (var i = 0; i < rings.Length; i++)
        {
            if (i % 2 == 0)
            {
                ringStarts.Add(rings[i]);
            }
            else
            {
                ringEnds.Add(rings[i]);
            }
        }

        var cur = root;
        IdentificationTreeNode? ringHead = null;
        var ringHeadStack = new Stack<IdentificationTreeNode>();

        for (var i = 0; i < keywords.Length; i++)
        {
            var nodes = cur
                .Children
                .Where(c => c.Text == keywords[i])
                .ToList();

            Debug.Assert(!nodes.Any() || nodes.Count() == 1);

            if (!nodes.Any())
            {
                var node = new IdentificationTreeNode(keywords[i]);
                cur.Children.Add(node);
                cur = node;
            }
            else
            {
                cur = nodes.First();
            }

            if (ringStarts.Contains(i))
            {
                if (ringHead != null)
                {
                    ringHeadStack.Push(ringHead);
                }

                ringHead = cur;
            }

            if (ringEnds.Contains(i))
            {
                Debug.Assert(ringHead != null);
                cur.Children.Add(ringHead!);

                if (ringHeadStack.Count != 0)
                {
                    ringHead = ringHeadStack.Pop();
                }
                else
                {
                    ringHead = null;
                }
            }
        }

        Debug.Assert(cur.Category == null); // make sure different category has different preorder traverse sequence.

        cur.Category = category;
    }
}
