// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

[AttributeUsage(AttributeTargets.Class, AllowMultiple = false)]
sealed class ContentTypeAttribute(string contentType) : Attribute
{
    public string ContentType { get; } = contentType;
}
