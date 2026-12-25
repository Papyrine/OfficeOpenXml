// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml;

[DebuggerDisplay("{QName,nq}")]
sealed class ElementFactory(in OpenXmlSchemaType type, Func<OpenXmlElement> factory)
{
    public OpenXmlSchemaType Type { get; } = type;

    public OpenXmlElement Create() => factory();

    public static ElementFactory Create<T>()
        where T : OpenXmlElement, new()
    {
        var instance = new T();

        return new(instance.Metadata.Type, static () => new T());
    }
}
