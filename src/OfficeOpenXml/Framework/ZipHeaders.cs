/// <summary>
/// Replaces what depends on the time and the operating system in the headers of a zip file, so that writing the same
/// document again gives the same bytes.
/// </summary>
/// <remarks>
/// System.IO.Packaging has no setting for either. The headers have a fixed size, so they are changed in place, without
/// writing the entries again.
/// </remarks>
static class ZipHeaders
{
    const int endSize = 22;
    const int maxCommentSize = ushort.MaxValue;
    const int entrySize = 46;

    // 1980-01-01, the first day a zip file can have, and what Office writes
    static readonly byte[] time = [0, 0, 0x21, 0];

    /// <summary>
    /// The same time, for entries that are created with <see cref="System.IO.Compression.ZipArchive"/>.
    /// </summary>
    public static DateTimeOffset Time { get; } = new(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);

    /// <summary>
    /// Changes the headers of the file in <paramref name="stream"/>. One that isn't as expected is left as it is, such as a
    /// file of more than 4 GB, which has its positions elsewhere.
    /// </summary>
    public static void Normalize(Stream stream)
    {
        // It can't once it was closed
        if (!stream.CanSeek || !stream.CanWrite)
        {
            return;
        }

        var position = stream.Position;

        if (TryFindDirectory(stream, out var directoryPosition, out var directorySize))
        {
            var directory = Read(stream, directoryPosition, directorySize);

            if (IsDirectory(directory) && NormalizeEntries(stream, directory))
            {
                stream.Position = directoryPosition;
                stream.Write(directory, 0, directory.Length);
                stream.Flush();
            }
        }

        stream.Position = position;
    }

    // Only a comment can be after the record that has the position, and few files have one
    static bool TryFindDirectory(Stream stream, out long position, out int size) =>
        TryFindDirectory(stream, endSize, out position, out size) ||
        TryFindDirectory(stream, endSize + maxCommentSize, out position, out size);

    static bool TryFindDirectory(Stream stream, int searchSize, out long position, out int size)
    {
        var length = stream.Length;
        var count = (int) Math.Min(length, searchSize);
        var end = Read(stream, length - count, count);

        for (var index = count - endSize; index >= 0; index--)
        {
            if (!HasSignature(end, index, 5, 6) ||
                index + endSize + ReadUInt16(end, index + 20) != count)
            {
                continue;
            }

            var directorySize = ReadUInt32(end, index + 12);
            position = ReadUInt32(end, index + 16);
            size = (int) Math.Min(directorySize, int.MaxValue);
            return position + directorySize <= length;
        }

        position = 0;
        size = 0;
        return false;
    }

    // Checked before anything is changed
    static bool IsDirectory(byte[] directory)
    {
        var index = 0;
        while (index < directory.Length)
        {
            if (index + entrySize > directory.Length ||
                !HasSignature(directory, index, 1, 2) ||
                ReadUInt32(directory, index + 42) == uint.MaxValue)
            {
                return false;
            }

            index += GetEntrySize(directory, index);
        }

        return index == directory.Length;
    }

    // Returns whether the directory was changed
    static bool NormalizeEntries(Stream stream, byte[] directory)
    {
        var isChanged = false;

        for (var index = 0; index < directory.Length; index += GetEntrySize(directory, index))
        {
            // The operating system, and the permissions that a file has on Unix
            isChanged |= Replace(directory, index + 5, 0);
            isChanged |= Replace(directory, index + 40, 0);
            isChanged |= Replace(directory, index + 41, 0);

            var hasTime = true;
            for (var offset = 0; offset < time.Length; offset++)
            {
                hasTime &= !Replace(directory, index + 12 + offset, time[offset]);
            }

            if (!hasTime)
            {
                // Each entry has the time again, in front of its content
                stream.Position = ReadUInt32(directory, index + 42) + 10;
                stream.Write(time, 0, time.Length);
                isChanged = true;
            }
        }

        return isChanged;
    }

    static bool Replace(byte[] bytes, int index, byte value)
    {
        if (bytes[index] == value)
        {
            return false;
        }

        bytes[index] = value;
        return true;
    }

    static int GetEntrySize(byte[] directory, int index) =>
        entrySize + ReadUInt16(directory, index + 28) + ReadUInt16(directory, index + 30) + ReadUInt16(directory, index + 32);

    static byte[] Read(Stream stream, long position, int count)
    {
        var bytes = new byte[count];
        stream.Position = position;
        stream.ReadExactly(bytes, 0, count);
        return bytes;
    }

    static bool HasSignature(byte[] bytes, int index, byte third, byte fourth) =>
        bytes[index] == 'P' &&
        bytes[index + 1] == 'K' &&
        bytes[index + 2] == third &&
        bytes[index + 3] == fourth;

    static int ReadUInt16(byte[] bytes, int index) =>
        bytes[index] | bytes[index + 1] << 8;

    static uint ReadUInt32(byte[] bytes, int index) =>
        (uint) (ReadUInt16(bytes, index) | ReadUInt16(bytes, index + 2) << 16);
}
