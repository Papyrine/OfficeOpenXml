// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

sealed class ElementEventFeature : IDisposable, IFeatureEvent<PartElementEventArgs>
{
    readonly Dictionary<OpenXmlPart, ElementContextHolder> rootElements = [];
    readonly IPartRootEventsFeature rootEvents;

    ElementEventFeature(IPartRootEventsFeature rootEvents)
    {
        this.rootEvents = rootEvents;

        this.rootEvents.Change += RootEventsChange;
    }

    public static ElementEventFeature GetOrAdd(OpenXmlPackage package)
    {
        if (package.Features.Get<ElementEventFeature>() is { } existing)
        {
            return existing;
        }

        package.AddPartRootEventsFeature();

        var feature = new ElementEventFeature(package.Features.GetRequired<IPartRootEventsFeature>());

        package.Features.GetRequired<IDisposableFeature>().Register(feature);
        package.Features.Set(feature);

        return feature;
    }

    public event Action<FeatureEventArgs<PartElementEventArgs>>? Change;

    void RootEventsChange(FeatureEventArgs<OpenXmlPart> obj)
    {
        if (obj.Type == EventType.Created)
        {
            Register(obj.Argument);
        }
        else if (obj.Type == EventType.Removed)
        {
            if (rootElements.Remove(obj.Argument, out var existing))
            {
                // Unregister events
                existing.Dispose();
            }
        }
    }

    void Register(OpenXmlPart part)
    {
        if (part.RootElement?.OpenXmlElementContext is not { } context)
        {
            return;
        }

        if (rootElements.TryGetValue(part, out var existing))
        {
            if (ReferenceEquals(existing.Context, context))
            {
                return;
            }

            // Unregister events
            existing.Dispose();

            rootElements.Remove(part);
        }

        context.ElementInserting += ContextElementInserting;
        context.ElementInserted += ContextElementInserted;
        context.ElementRemoved += ContextElementRemoved;
        context.ElementRemoving += ContextElementRemoving;

        rootElements.Add(part, new(context, Dispose));

        RaiseOnLoad(part);

        void ContextElementInserting(object? sender, ElementEventArgs e) => Change?.Invoke(new(EventType.Adding, new(part, e)));

        void ContextElementInserted(object? sender, ElementEventArgs e) => Change?.Invoke(new(EventType.Added, new(part, e)));

        void ContextElementRemoved(object? sender, ElementEventArgs e) => Change?.Invoke(new(EventType.Removed, new(part, e)));

        void ContextElementRemoving(object? sender, ElementEventArgs e) => Change?.Invoke(new(EventType.Removing, new(part, e)));

        void Dispose()
        {
            context.ElementInserting -= ContextElementInserting;
            context.ElementInserted -= ContextElementInserted;
            context.ElementRemoved -= ContextElementRemoved;
            context.ElementRemoving -= ContextElementRemoving;
        }
    }

    void RaiseOnLoad(OpenXmlPart part)
    {
        if (part.RootElement is null ||
            Change is not { } onChange)
        {
            return;
        }

        foreach (var element in part.RootElement.Descendants())
        {
            onChange(new(EventType.Reloading, new(part, element, null)));
        }
    }

    public void Dispose() => rootEvents.Change -= RootEventsChange;

    readonly struct ElementContextHolder(OpenXmlElementContext context, Action action)
    {
        public OpenXmlElementContext Context { get; } = context;

        public void Dispose() => action();
    }
}
