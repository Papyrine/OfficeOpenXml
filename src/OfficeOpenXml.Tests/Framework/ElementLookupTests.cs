// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Diagnostics.CodeAnalysis;
using OfficeOpenXml.Features;
using static TestUtility;

namespace OfficeOpenXml.Framework.Tests;

public class ElementLookupTests
{
    /// <summary>
    /// Every element, with the children it can have.
    /// </summary>
    [Test]
    public async Task BuiltInOpenXmlElements() =>
        await Verify(Serialize(GetBuiltIn()), "json");

    [Test]
    public async Task VerifyTypedRootsCanBeCreatedWord()
    {
        // Arrange
        using var word = WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
        using var excel = SpreadsheetDocument.Create(new MemoryStream(), SpreadsheetDocumentType.Workbook);
        using var ppt = PresentationDocument.Create(new MemoryStream(), PresentationDocumentType.Presentation);

        var feature = new CompositeRootElementFeature(word, excel, ppt);
        var allTypedParts = typeof(WordprocessingDocument).Assembly
            .GetTypes()
            .Where(t => !t.IsAbstract && typeof(OpenXmlPartRootElement).IsAssignableFrom(t))
            .ToList();

        await Assert.That(allTypedParts.Count).IsEqualTo(103);

        // Act/Assert
        foreach (var rootType in allTypedParts)
        {
            var root = ((OpenXmlElement) Activator.CreateInstance(rootType)!)!;
            await Assert.That(feature.TryCreate(root.QName, out var created)).IsTrue();
            await Assert.That(created!.GetType()).IsEqualTo(rootType);
        }
    }

    /// <summary>
    /// Children are found by name in a sorted list, which is searched in two ways depending on its length.
    /// </summary>
    [Test]
    public async Task EveryChildIsCreatedFromItsName()
    {
        var problems = new List<string>();
        var unknown = new OpenXmlQualifiedName("urn:not-a-child", "missing");
        var lists = 0;
        var longLists = 0;

        foreach (var type in GetBuiltInTypes())
        {
            if (type.GetConstructor([]) is null)
            {
                continue;
            }

            var children = ((OpenXmlElement) Activator.CreateInstance(type)!).Metadata.Children;
            var names = children.Elements.Select(_ => _.Type.Name).ToList();

            lists++;
            if (names.Count > 4)
            {
                longLists++;
            }

            if (names.Distinct().Count() != names.Count)
            {
                problems.Add($"{type.FullName} has two children with the same name");
            }

            foreach (var name in names)
            {
                if (children.Create(name) is not { } child || !child.QName.Equals(name))
                {
                    problems.Add($"{type.FullName} didn't create {name}");
                }
            }

            if (children.Create(unknown) is not null)
            {
                problems.Add($"{type.FullName} created {unknown}");
            }
        }

        await Assert.That(problems).IsEmpty();
        await Assert.That(lists - longLists).IsGreaterThan(100);
        await Assert.That(longLists).IsGreaterThan(100);
    }

#if NET
    /// <summary>
    /// Reading creates each element this way, so anything more than the element adds up.
    /// </summary>
    [Test]
    public async Task CreatingAChildOnlyAllocatesTheChild()
    {
        var fewChildren = new Spreadsheet.Row().Metadata.Children;
        var manyChildren = new Wordprocessing.RunProperties().Metadata.Children;
        var cell = new Spreadsheet.Cell().QName;
        var bold = new Wordprocessing.Bold().QName;

        await Assert.That(fewChildren.Count).IsLessThanOrEqualTo(4);
        await Assert.That(manyChildren.Count).IsGreaterThan(4);
        await Assert.That(fewChildren.Create(cell)).IsTypeOf<Spreadsheet.Cell>();
        await Assert.That(manyChildren.Create(bold)).IsTypeOf<Wordprocessing.Bold>();
        await Assert.That(Allocated(() => fewChildren.Create(cell))).IsEqualTo(Allocated(() => new Spreadsheet.Cell()));
        await Assert.That(Allocated(() => manyChildren.Create(bold))).IsEqualTo(Allocated(() => new Wordprocessing.Bold()));
    }

    static long Allocated(Func<object?> create)
    {
        // Leaves out what is only created once
        create();

        var before = GC.GetAllocatedBytesForCurrentThread();
        for (var i = 0; i < 50; i++)
        {
            create();
        }

        return GC.GetAllocatedBytesForCurrentThread() - before;
    }
#endif

    static readonly Type[] typesFromFramework =
    [
        typeof(OpenXmlPartRootElement),
        typeof(AlternateContent),
        typeof(AlternateContentChoice),
        typeof(AlternateContentFallback),
        typeof(OpenXmlMiscNode),
        typeof(OpenXmlUnknownElement),
    ];

    static IEnumerable<LookupData> GetBuiltIn() =>
        GetBuiltInTypes().Select(type => new LookupData(type));

    static IEnumerable<Type> GetBuiltInTypes() => typeof(SpreadsheetDocument).GetTypeInfo().Assembly.GetTypes()
        .Where(t => !t.GetTypeInfo().IsAbstract && typeof(OpenXmlElement).GetTypeInfo().IsAssignableFrom(t))
        .Concat(typesFromFramework)
        .Distinct()
        .OrderBy(type => type.FullName, StringComparer.Ordinal);

    sealed class CompositeRootElementFeature : IRootElementFeature
    {
        readonly IRootElementFeature[] features;

        public CompositeRootElementFeature(params OpenXmlPackage[] package) =>
            features = package.Select(p => p.Features.GetRequired<IRootElementFeature>()).ToArray();

        public bool TryCreate(in OpenXmlQualifiedName qname, [NotNullWhen(true)] out OpenXmlElement? element)
        {
            foreach (var feature in features)
            {
                if (feature.TryCreate(qname, out element))
                {
                    return true;
                }
            }

            element = null;
            return false;
        }
    }

    class LookupData
    {
        public LookupData(Type type)
        {
            Element = type.FullName;

            ElementFactoryCollection GetLookup()
            {
                if (type.GetConstructor([]) is not null)
                {
                    var instance = (OpenXmlElement) Activator.CreateInstance(type)!;
                    return instance.Metadata.Children;
                }
                else
                {
                    return ElementFactoryCollection.Empty;
                }
            }

            Children = GetLookup().Elements.Select(t => new OpenXmlTypeProxy(t.Type));
        }

        public string? Element { get; }

        public IEnumerable<OpenXmlTypeProxy> Children { get; }
    }

    class OpenXmlTypeProxy(OpenXmlSchemaType type)
    {
        public OpenXmlQualifiedName Name { get; } = type.Name;

        public OpenXmlQualifiedName Type { get; } = type.Type;
    }
}
