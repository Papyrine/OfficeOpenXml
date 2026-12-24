// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

readonly struct TypeOf(string type)
{
    public string Type { get; } = type;
}
