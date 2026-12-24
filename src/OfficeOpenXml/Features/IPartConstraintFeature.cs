// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Collections.Generic;
using DocumentFormat.OpenXml.Framework;

namespace DocumentFormat.OpenXml.Features;

internal interface IPartConstraintFeature
{
    bool TryGetRule(string relationshipId, out PartConstraintRule rule);

    IEnumerable<PartConstraintRule> Rules { get; }
}
