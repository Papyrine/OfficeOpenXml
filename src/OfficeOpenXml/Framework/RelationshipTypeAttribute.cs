// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

[AttributeUsage(AttributeTargets.Class, AllowMultiple = false, Inherited = true)]
sealed class RelationshipTypeAttribute(string relationshipType) : Attribute
{
    public string RelationshipType { get; } = relationshipType;
}
