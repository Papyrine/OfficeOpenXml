// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Generator.Editor;
using OfficeOpenXml.Generator.Models;

namespace OfficeOpenXml.Generator;

/// <summary>
/// Code generator for the namespace-related Linq-to-Xml classes.
/// </summary>
public static class LinqGeneratorExtensions
{
    const string emptyNamespace = "NoNamespace";

    public static IEnumerable<(string ClassName, string Contents)> GenerateLinqFiles(this OpenXmlGeneratorServices services)
    {
        var visitor = new LinqVisitor(services);
        var fieldInfos = visitor.Visit();

        var fieldInfoGroupings = fieldInfos.Values
            .GroupBy(_ => _.Prefix)
            .OrderBy(_ => _.Key, StringComparer.Ordinal)
            .ToList();

        foreach (var fieldInfoGrouping in fieldInfoGroupings)
        {
            var prefix = fieldInfoGrouping.Key;
            var fieldNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // This order decides which of two names that only differ by case gets the underscore, so it is part
            // of the public API. Lower case comes first. That used to depend on the culture of the computer: most
            // put lower case first, but Danish and Turkish don't.
            var byName = fieldInfoGrouping
                .OrderBy(_ => _.LocalName, StringComparer.OrdinalIgnoreCase)
                .ThenByDescending(_ => _.LocalName, StringComparer.Ordinal);

            foreach (var info in byName)
            {
                // Some names contain dashes, which we need to replace.
                var fieldName = info.LocalName
                    .Replace('-', '_');

                // Ensure the field name is not equal to the prefix, which we use for the XNamespace field.
                fieldName = fieldName != prefix ? fieldName : fieldName + "_";

                // Ensure CLS-compliance by making field names unique.
                while (!fieldNames.Add(fieldName))
                {
                    fieldName += "_";
                }

                // Finally, ensure the field name is a valid identifier.
                if (!ValidIdentifierHelper.IsValidIdentifier(fieldName))
                {
                    fieldName = '@' + fieldName;
                }

                info.FieldName = fieldName;
            }
        }

        foreach (var fieldInfoGrouping in fieldInfoGroupings)
        {
            var prefix = fieldInfoGrouping.Key;
            var namespaceName = fieldInfoGrouping.First().NamespaceName;
            var classFieldInfos = fieldInfoGrouping.OrderBy(_ => _.LocalName, StringComparer.OrdinalIgnoreCase);

            var className = GetClassName(prefix);

            using var output = new StringWriter
            {
                NewLine = "\n"
            };

            GenerateClassFilePreamble(output);
            GenerateClass(output, prefix, namespaceName, classFieldInfos);

            yield return (className, output.ToString());
        }
    }

    static string GetClassName(string prefix) =>
        string.IsNullOrEmpty(prefix) ? emptyNamespace : prefix.ToUpperInvariant();

    static void GenerateClassFilePreamble(TextWriter output)
    {
        output.WriteGeneratedFileStart();
        output.WriteLine("// Copyright (c) Microsoft. All rights reserved.");
        output.WriteLine("// Licensed under the MIT license. See LICENSE file in the project root for full license information.");
        output.WriteLine();
        output.WriteLine("using System.Xml.Linq;");

        output.WriteLine();
        output.WriteLine("namespace OfficeOpenXml.Linq;");
        output.WriteLine();
    }

    static void GenerateClass(
        TextWriter output,
        string prefix,
        string namespaceName,
        IEnumerable<FieldInfo> classFieldInfos)
    {
        // Determine the namespace identifier for the class comment:
        // - 'empty',
        // - 'xmlns="namespaceName"', or
        // - 'xmlns:prefix="namespaceName"'.
        var xmlnsAttribute = string.IsNullOrEmpty(prefix)
            ? string.IsNullOrEmpty(namespaceName) ? "empty" : $"xmlns=\"{namespaceName}\""
            : $"xmlns:{prefix}=\"{namespaceName}\"";

        // Determine what we are declaring in the namespace-related class:
        // - "XNamespace and XName fields" or
        // - "XName fields".
        var theSubjectMatter = xmlnsAttribute != "empty" ? "XNamespace and XName fields" : "XName fields";

        // Derive the class name from the prefix. If the prefix is empty, use
        // "NoNamespace" for compatibility with the Open XML PowerTools.
        var className = GetClassName(prefix);

        output.WriteSummaryLine($"Declares {theSubjectMatter} for the {xmlnsAttribute} namespace.");

        // Begin the class declaration.
        output.WriteLine($"public static partial class {className}");
        output.WriteLine('{');

        // Emit the XNamespace field and determine the RHS prefix of the field declaration.
        var fieldRhsPrefix = string.Empty;

        if (!string.IsNullOrEmpty(namespaceName))
        {
            var namespaceField = "Namespace";

            if (!string.IsNullOrEmpty(prefix))
            {
                namespaceField = prefix;
            }

            output.WriteLine($"""    public static readonly XNamespace {namespaceField} = "{namespaceName}";""");
            output.WriteLine();
            fieldRhsPrefix = $"{namespaceField} + ";
        }

        // The fields have no comments: each has the name of its element or attribute, and the class has the namespace.
        foreach (var info in classFieldInfos)
        {
            output.WriteLine($"""    public static readonly XName {info.FieldName} = {fieldRhsPrefix}"{info.LocalName}";""");
        }

        // End class declaration.
        output.WriteLine('}');
    }
}
