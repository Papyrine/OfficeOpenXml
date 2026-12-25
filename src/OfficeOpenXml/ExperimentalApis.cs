// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

static class ExperimentalApis
{
    internal const string Message = "This is an experimental APIs and is subject to change";
    internal const string UrlFormat = "https://aka.ms/openxmlsdk-diagnostics#{0}";

    public const string IPackage = "OOXML0001";
    public const string PackageBuilder = "OOXML0002";

    // No API has this one at the moment. It stays so that the number isn't given to something else.
    public const string AOT = "OOXML0003";

    public const string Framework = "OOXML0004";
}
