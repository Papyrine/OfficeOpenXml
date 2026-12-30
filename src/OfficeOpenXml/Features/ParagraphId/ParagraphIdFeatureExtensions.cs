// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Features;

/// <summary>
/// Extensions to add paragraph id generation to a document
/// </summary>
public static class ParagraphIdFeatureExtensions
{
    /// <summary>
    /// Add the paragraph id feature if not already registered.
    /// </summary>
    /// <param name="doc">Document to add feature to.</param>
    /// <param name="options">Options of how paragraph ids should be generated.</param>
    [SuppressMessage("Reliability", "CA2000:Dispose objects before losing scope", Justification = "Registered for disposal")]
    public static void AddParagraphIdFeature(this WordprocessingDocument doc, ParagraphIdOptions? options = default)
    {
        options ??= new();

        doc.AddParagraphIdGeneratorFeature();

        if (doc.Features.Get<IParagraphIdCollectionFeature>() is null)
        {
            doc.AddPartEventsFeature();

            var feature = new WordDocumentParagraphIdCollectionFeature(
                doc,
                options,
                doc.Features.GetRequired<IPartEventsFeature>(),
                ElementEventFeature.GetOrAdd(doc));

            doc.Features.GetRequired<IDisposableFeature>().Register(feature);
            doc.Features.Set<IParagraphIdCollectionFeature>(feature);

            feature.Initialize();
        }
    }

    /// <summary>
    /// Adds a <see cref="IParagraphIdGeneratorFeature"/> if not already available.
    /// </summary>
    /// <param name="doc">Document to add generator to.</param>
    public static void AddParagraphIdGeneratorFeature(this WordprocessingDocument doc)
    {
        if (doc.Features.Get<IParagraphIdGeneratorFeature>() is null)
        {
            doc.AddRandomNumberGeneratorFeature();
            doc.Features.Set<IParagraphIdGeneratorFeature>(new ParagraphIdGeneratorFeature(doc.Features, doc.Features.GetRequired<IRandomNumberGeneratorFeature>()));
        }
    }
}
