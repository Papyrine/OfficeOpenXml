// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Globalization;
using OfficeOpenXml.Generator;
using OfficeOpenXml.Generator.Editor;
using OfficeOpenXml.Generator.Models;

/// <summary>
/// Writes calls to the methods of the Particle class in the library, which has one for each <see cref="ParticleType"/>.
/// </summary>
static class ParticleWriterExtensions
{
    public static void WriteParticle(this IndentedTextWriter writer, OpenXmlGeneratorServices services, SchemaType containingType, Particle particle)
    {
        var list = writer.TrackDelimiter(newLineCount: 1);

        foreach (var occurs in particle.Occurs)
        {
            list.AddDelimiter();

            writer.Write("Particle.");
            writer.Write(particle.Kind);
            writer.Write('(');

            var arguments = GetArguments(services, containingType, particle, occurs).ToList();
            writer.WriteJoin(", ", arguments);
            writer.WriteChildren(services, containingType, particle.Items, hasArguments: arguments.Count > 0);

            writer.Write(')');
        }
    }

    // Each child is on its own line, below the arguments. The closing brackets follow the last one. The children have to
    // be in a collection expression: the Particle class in the library says why.
    static void WriteChildren(this IndentedTextWriter writer, OpenXmlGeneratorServices services, SchemaType containingType, IReadOnlyList<Particle> children, bool hasArguments)
    {
        if (children.Count == 0)
        {
            return;
        }

        if (hasArguments)
        {
            writer.Write(", ");
        }

        writer.Write('[');
        writer.Indent++;
        writer.WriteLine();

        var list = writer.TrackDelimiter(newLineCount: 1);

        foreach (var child in children)
        {
            list.AddDelimiter();
            writer.WriteParticle(services, containingType, child);
        }

        writer.Indent--;
        writer.Write(']');
    }

    static IEnumerable<string> GetArguments(OpenXmlGeneratorServices services, SchemaType containingType, Particle particle, ParticleVersion occurs)
    {
        if (particle.Kind == ParticleType.Element)
        {
            yield return $"{services.FindClassName(particle.Name!, containingType)}.ElementType";
        }
        else if (particle is {Kind: ParticleType.Any, Namespace: { } ns})
        {
            yield return GetNamespace(ns);
        }

        var version = GetVersion(particle, occurs);

        // The children come after the other arguments, so those can't be left out before a version or a filter
        var needsOccurs = particle.Items.Count > 0 && (version is not null || particle.RequireFilter);

        if (needsOccurs || occurs is not {Min: 1, Max: 1})
        {
            yield return occurs.Min.ToString(CultureInfo.InvariantCulture);
            yield return occurs.Max.ToString(CultureInfo.InvariantCulture);
        }

        if (version is not null)
        {
            yield return $"version: FileFormatVersions.{version}";
        }

        if (particle.RequireFilter)
        {
            yield return "requireFilter: true";
        }
    }

    static OfficeVersion? GetVersion(Particle particle, ParticleVersion occurs)
    {
        if (occurs.IncludeVersion)
        {
            return occurs.Version;
        }

        if (particle.InitialVersion != OfficeVersion.Office2007)
        {
            return particle.InitialVersion;
        }

        return null;
    }

    static string GetNamespace(string ns)
        => ns switch
        {
            "##local" => "XsdAny.Local",
            "##any" => "XsdAny.Any",
            "##other" => "XsdAny.Other",
            "##targetNamespace" => "XsdAny.TargetNamespace",
            _ => $"\"{ns}\"",
        };
}
