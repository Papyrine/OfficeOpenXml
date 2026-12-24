// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Packaging;

internal interface ISaveFeature
{
    void Save(OpenXmlPartContainer container);

    void Register(Action<OpenXmlPartContainer> container);
}
