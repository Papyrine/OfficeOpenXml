// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml.Linq;

/// <summary>
/// Opens packages with the pipeline that an <see cref="OpenXmlPackageBuilder{TPackage}"/> built.
/// </summary>
[SuppressMessage("Reliability", "CA2000:Dispose objects before losing scope", Justification = "Disposable is registered with package")]
sealed class PackageFactory<TPackage>(Func<TPackage> create, PackageDelegate<TPackage> pipeline)
    where TPackage : OpenXmlPackage
{
    /// <summary>
    /// Gets or sets what fills a new package. It runs at the end of the pipeline.
    /// </summary>
    public PackageDelegate<TPackage>? Template { get; set; }

    /// <summary>
    /// Creates a package that is stored in <paramref name="storage"/>, and runs the pipeline on it.
    /// </summary>
    public TPackage Create(PackageFeatureBase storage)
    {
        var package = create();

        storage.Register(package.Features);

        package.Features.Set<TemplateFeature>(new(Template));
        pipeline(package);
        package.Features.Set<TemplateFeature>(null);

        return package;
    }

    /// <summary>
    /// Creates a package in memory.
    /// </summary>
    public TPackage Open() => Open(new MemoryStream(), PackageOpenMode.Create);

    /// <summary>
    /// Opens the <paramref name="stream"/> with the given <paramref name="mode"/>.
    /// </summary>
    public TPackage Open(Stream stream, PackageOpenMode mode) => Create(new StreamPackageFeature(stream, mode));

    /// <summary>
    /// Opens the <paramref name="file"/> with the given <paramref name="mode"/>.
    /// </summary>
    public TPackage Open(string file, PackageOpenMode mode) => Create(new FilePackageFeature(file, mode));

    /// <summary>
    /// Opens the <paramref name="package"/>.
    /// </summary>
    public TPackage Open(Package package) => Create(new PackageFeature(package));

    public TPackage Open(string file, bool isEditing)
        => Open(file, isEditing ? PackageOpenMode.ReadWrite : PackageOpenMode.Read);

    public TPackage Open(Stream stream, bool isEditing)
        => Open(stream, isEditing ? PackageOpenMode.ReadWrite : PackageOpenMode.Read);

    /// <summary>
    /// Fills a new package with a copy of the file at <paramref name="path"/>, as a document of the given <paramref name="type"/>.
    /// </summary>
    public PackageFactory<TPackage> WithTemplate<TType>(string path, TType type)
        where TType : struct
    {
        // One without a template, because opening the template would otherwise open it again
        var templateFactory = new PackageFactory<TPackage>(create, pipeline);

        Template += package =>
        {
            // The template is closed once it is copied. It is read from its file and no longer from a copy of
            // that, so the file would stay open until the template was finalized.
            using var template = templateFactory.Open(path, PackageOpenMode.Read);
            template.Clone(package);

            var typeFeature = package.Features.GetRequired<IDocumentTypeFeature<TType>>();

            if (!EqualityComparer<TType>.Default.Equals(typeFeature.Current, type))
            {
                typeFeature.ChangeDocumentType(type);
            }
        };

        return this;
    }

    /// <summary>
    /// Fills a new package with the parts in the Flat OPC <paramref name="text"/>.
    /// </summary>
    public PackageFactory<TPackage> WithFlatOpcTemplate(string text, bool? isEditable = default)
        => WithFlatOpcTemplate(XDocument.Parse(text), isEditable);

    /// <summary>
    /// Fills a new package with the parts in the Flat OPC <paramref name="document"/>.
    /// </summary>
    public PackageFactory<TPackage> WithFlatOpcTemplate(XDocument document, bool? isEditable = default)
    {
        Template += package =>
        {
            var p = package.Features.GetRequired<IPackageFeature>().Package;

            if (p.GetParts().Any())
            {
                throw new InvalidOperationException("FlatOpc must be loaded into an empty package");
            }

            if (document.Root is not null)
            {
                FlatOpcExtensions.AddPackageParts(document.Root, p);
            }

#if NETFRAMEWORK
            if (package.CanSave)
            {
                package.Save();
            }
#endif

            if (isEditable.HasValue)
            {
                package.Reload(isEditable);
            }
        };

        return this;
    }

    /// <summary>
    /// Takes the template through the pipeline, which is shared by all packages.
    /// </summary>
    internal sealed class TemplateFeature(PackageDelegate<TPackage>? initializer)
    {
        public void Initialize(TPackage package) => initializer?.Invoke(package);
    }
}
