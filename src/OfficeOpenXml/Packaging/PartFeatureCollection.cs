// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Features;
using OfficeOpenXml.Packaging;

partial class PartFeatureCollection :
    FeatureCollectionBase,
    ITargetFeature,
    IPartConstraintFeature,
    IContentTypeFeature,
    IKnownDataPartFeature,
    IDisposableFeature,
    IContainerDisposableFeature
{
    readonly OpenXmlPart part;
    Action? disposable;
    AnnotationsFeature? annotationsFeature;

    public PartFeatureCollection(OpenXmlPart part) => this.part = part;

    protected override IFeatureCollection? Parent => part?._openXmlPackage?.Features;

    string ITargetFeature.Path => ".";

    string ITargetFeature.Extension => ".xml";

    string ITargetFeature.Name => string.Empty;

    protected override object? GetKnown(Type key)
    {
        if (key == typeof(AnnotationsFeature))
        {
            return annotationsFeature ??= new();
        }

        return null;
    }

    protected override IEnumerable<Type> KnownTypes => [typeof(AnnotationsFeature)];

    IEnumerable<PartConstraintRule> IPartConstraintFeature.Rules => [];

    bool IContentTypeFeature.IsConstant => part is IFixedContentTypePart;

    bool IPartConstraintFeature.TryGetRule(string relationshipId, out PartConstraintRule rule)
    {
        rule = default;
        return false;
    }

    bool IKnownDataPartFeature.IsKnown(string relationshipId) => false;

    void IDisposableFeature.Register(Action disposable) => this.disposable = disposable + this.disposable;

    void IContainerDisposableFeature.Dispose()
    {
        disposable?.Invoke();
        disposable = null;
    }
}
