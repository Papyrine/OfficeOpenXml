// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;

internal static class TestUtility
{
    static readonly JsonSerializerOptions _options = new()
    {
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
        Converters =
        {
            new OpenXmlNamespaceConverter(),
            new OpenXmlQNameConverter(),
            new JsonStringEnumConverter(),
        },
        WriteIndented = true,
    };

    public static string Serialize<T>(T obj) => JsonSerializer.Serialize(obj, _options);

    sealed class OpenXmlQNameConverter : JsonConverter<OpenXmlQualifiedName>
    {
        public override OpenXmlQualifiedName Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options) => throw new NotImplementedException();

        public override void Write(Utf8JsonWriter writer, OpenXmlQualifiedName value, JsonSerializerOptions options) => writer.WriteStringValue($"{value.Namespace}*{value.Name}");
    }

    sealed class OpenXmlNamespaceConverter : JsonConverter<OpenXmlNamespace>
    {
        public override OpenXmlNamespace Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options) => throw new NotImplementedException();

        public override void Write(Utf8JsonWriter writer, OpenXmlNamespace value, JsonSerializerOptions options) => writer.WriteStringValue(value.ToString());
    }
}
