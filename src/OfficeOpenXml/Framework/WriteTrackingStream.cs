/// <summary>
/// Knows whether anything was written to the stream.
/// </summary>
sealed class WriteTrackingStream(Stream innerStream) : DelegatingStream(innerStream)
{
    public bool IsWritten { get; set; }

    public override void SetLength(long value)
    {
        IsWritten = true;
        base.SetLength(value);
    }

    public override void Write(byte[] buffer, int offset, int count)
    {
        IsWritten = true;
        base.Write(buffer, offset, count);
    }

#if NET
    public override void Write(ReadOnlySpan<byte> buffer)
    {
        IsWritten = true;
        base.Write(buffer);
    }
#endif

    public override void WriteByte(byte value)
    {
        IsWritten = true;
        base.WriteByte(value);
    }

    public override Task WriteAsync(byte[] buffer, int offset, int count, Cancel cancel)
    {
        IsWritten = true;
        return base.WriteAsync(buffer, offset, count, cancel);
    }

#if NET
    public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, Cancel cancel = default)
    {
        IsWritten = true;
        return base.WriteAsync(buffer, cancel);
    }
#endif

    public override IAsyncResult BeginWrite(byte[] buffer, int offset, int count, AsyncCallback? callback, object? state)
    {
        IsWritten = true;
        return base.BeginWrite(buffer, offset, count, callback, state);
    }
}
