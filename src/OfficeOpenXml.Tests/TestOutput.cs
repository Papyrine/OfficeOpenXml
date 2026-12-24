// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using DocumentFormat.OpenXml.Framework.Tests;

namespace DocumentFormat.OpenXml.Tests
{
    internal static class TestOutput
    {
        public static string WriteObjectToTempFile<T>(string name, T obj)
        {
            var path = Path.GetTempFileName();

            Console.WriteLine($"Wrote {name} to temp path {path}");

            File.WriteAllText(path, TestUtility.Serialize(obj));

            return path;
        }
    }
}
