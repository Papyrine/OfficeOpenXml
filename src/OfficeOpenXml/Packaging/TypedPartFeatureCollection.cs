// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Packaging;

/// <summary>
/// An implementation that is used to provide information for strongly typed <see cref="OpenXmlPart"/>.
/// </summary>
abstract class TypedPartFeatureCollection(OpenXmlPart part) : PartFeatureCollection(part),
    IPartConstraintFeature,
    IKnownDataPartFeature
{
    IEnumerable<PartConstraintRule> IPartConstraintFeature.Rules => [];

    bool IKnownDataPartFeature.IsKnown(string relationshipId) => false;

    bool IPartConstraintFeature.TryGetRule(string relationshipId, out PartConstraintRule rule)
    {
        rule = default;
        return false;
    }
}
