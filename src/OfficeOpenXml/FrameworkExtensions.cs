// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

static class FrameworkExtensions
{
    public static bool IsNullOrEmpty([NotNullWhen(false)] this string? str)
        => string.IsNullOrEmpty(str);

    public static MemoryStream CopyToMemoryStream(this Stream stream)
    {
        if (stream.Length > int.MaxValue)
        {
            throw new OpenXmlPackageException(ExceptionMessages.DocumentTooBig);
        }

        var memoryStream = new MemoryStream(Convert.ToInt32(stream.Length));
        stream.CopyTo(memoryStream);

        return memoryStream;
    }

    public static MemoryStream CopyToMemoryStream(this OpenXmlPart part)
    {
        // Getting the stream of an empty part unloads its root element, which may not be saved yet
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read, unloadRootOnChange: false);
        return stream.CopyToMemoryStream();
    }
}
