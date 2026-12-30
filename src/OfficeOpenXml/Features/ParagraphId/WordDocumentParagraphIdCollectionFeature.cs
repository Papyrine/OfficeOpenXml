// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Wordprocessing;

sealed class WordDocumentParagraphIdCollectionFeature(
    WordprocessingDocument doc,
    ParagraphIdOptions options,
    IPartEventsFeature partEvents,
    ElementEventFeature elementEvents) :
    IParagraphIdCollectionFeature,
    IDisposable
{
    readonly Dictionary<OpenXmlPart, HashSet<string>> parts = [];

    internal void Initialize()
    {
        Register(doc);
        RegisterEvents();
    }

    public bool Contains(string paraId)
    {
        foreach (var part in parts)
        {
            if (part.Value.Contains(paraId))
            {
                return true;
            }
        }

        return false;
    }

    public int Count
    {
        get
        {
            var count = 0;

            foreach (var names in parts.Values)
            {
                count += names.Count;
            }

            return count;
        }
    }

    void RegisterEvents()
    {
        elementEvents.Change += ElementsChange;
        partEvents.Change += PartEventsChange;
    }

    void UnregisterEvents()
    {
        elementEvents.Change -= ElementsChange;
        partEvents.Change -= PartEventsChange;
    }

    void ElementsChange(FeatureEventArgs<PartElementEventArgs> obj)
    {
        if (obj.Type == EventType.Removed)
        {
            if (TryGetParagraphId(obj.Argument.Element, out var paraId) && paraId is not null && parts.TryGetValue(obj.Argument.Part, out var set))
            {
                set.Remove(paraId);
            }
        }
        else if (obj.Type is EventType.Reloading or EventType.Adding)
        {
            if (IsParagraphContainerPart(obj.Argument.Part))
            {
                Register(obj.Argument.Part, obj.Argument.Element);
            }
        }
    }

    void PartEventsChange(FeatureEventArgs<OpenXmlPart> obj)
    {
        if (obj.Type == EventType.Removed)
        {
            parts.Remove(obj.Argument);
        }
    }

    void Register(WordprocessingDocument wordDocument)
    {
        foreach (var part in wordDocument.GetAllParts())
        {
            Register(part);
        }
    }

    void Register(OpenXmlPart openXmlPart)
    {
        if (!IsParagraphContainerPart(openXmlPart))
        {
            return;
        }

        var rootElement = openXmlPart.RootElement;
        if (rootElement is null)
        {
            return;
        }

        foreach (var element in rootElement.Descendants())
        {
            Register(openXmlPart, element);
        }
    }

    void Register(OpenXmlPart part, OpenXmlElement element)
    {
        if (TryGetParagraphId(element, out var paraId))
        {
            if (paraId is not null)
            {
                var collection = doc.Features.GetRequired<IParagraphIdCollectionFeature>();

                if (options.EnsureUniquenessOnExistingNodes && collection.Contains(paraId))
                {
                    var generator = doc.Features.GetRequired<IParagraphIdGeneratorFeature>();

                    paraId = generator.CreateUniqueParagraphId();
                    SetParagraphId(element, paraId);
                }

                Add(part, paraId);
            }
            else if (options.AutoGenerateIds)
            {
                var generator = doc.Features.GetRequired<IParagraphIdGeneratorFeature>();

                paraId = generator.CreateUniqueParagraphId();
                SetParagraphId(element, paraId);

                Add(part, paraId);
            }
        }
    }

    void Add(OpenXmlPart part, string paraId)
    {
        if (!parts.TryGetValue(part, out var set))
        {
            set = [with(ParagraphIdCollectionFeature.Comparer)];
            parts[part] = set;
        }

        set.Add(paraId);
    }

    static bool TryGetParagraphId(OpenXmlElement element, out string? paraId)
    {
        if (element is Paragraph p)
        {
            paraId = p.ParagraphId;
            return true;
        }

        if (element is TableRow row)
        {
            paraId = row.ParagraphId;
            return true;
        }

        paraId = null;
        return false;
    }

    static void SetParagraphId(OpenXmlElement element, string paraId)
    {
        if (element is Paragraph p)
        {
            p.ParagraphId = paraId;
        }
        else if (element is TableRow row)
        {
            row.ParagraphId = paraId;
        }
        else
        {
            throw new NotSupportedException();
        }
    }

    static bool IsParagraphContainerPart(OpenXmlPart part) => part is MainDocumentPart or
            WordprocessingCommentsPart or
            HeaderPart or
            FooterPart or
            FootnotesPart or
            EndnotesPart;

    public void Dispose() => UnregisterEvents();

    public IEnumerator<string> GetEnumerator()
    {
        foreach (var part in parts)
        {
            foreach (var paraId in part.Value)
            {
                yield return paraId;
            }
        }
    }

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
