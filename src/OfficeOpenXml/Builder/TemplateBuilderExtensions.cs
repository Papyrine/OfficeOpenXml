// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Diagnostics.CodeAnalysis;
using OfficeOpenXml.Features;
using OfficeOpenXml.Packaging;

/// <summary>
/// A collection of extensions to add a template as part of the <see cref="IPackageBuilder{TPackage}"/>.
/// </summary>
[Experimental(ExperimentalApis.PackageBuilder, UrlFormat = ExperimentalApis.UrlFormat)]
[Obsolete(ExperimentalApis.Message, DiagnosticId = ExperimentalApis.PackageBuilder, UrlFormat = ExperimentalApis.UrlFormat)]
static class TemplateBuilderExtensions
{
    public static IPackageFactory<TPackage> WithTemplate<TPackage, TType>(this IPackageFactory<TPackage> packageFactory, string path, TType type)
        where TPackage : OpenXmlPackage
        where TType : struct
        => packageFactory.WithTemplate(templateFactory => templateFactory.Open(path, PackageOpenMode.Read), type);

    public static IPackageFactory<TPackage> WithTemplate<TPackage, TType>(this IPackageFactory<TPackage> factory, Func<IPackageFactory<TPackage>, TPackage> templateActivator, TType type)
        where TPackage : OpenXmlPackage
        where TType : struct
    {
        var templateFactory = factory.New();

        factory.Template += package =>
        {
            // The template is closed once it is copied. It is read from its file and no longer from a copy of
            // that, so the file would stay open until the template was finalized.
            using var template = templateActivator(templateFactory);
            template.Clone(package);

            var typeFeature = package.Features.GetRequired<IDocumentTypeFeature<TType>>();

            if (!EqualityComparer<TType>.Default.Equals(typeFeature.Current, type))
            {
                typeFeature.ChangeDocumentType(type);
            }
        };

        return factory;
    }
}
