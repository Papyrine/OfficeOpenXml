// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

abstract class DelegatingStream : Stream
{
    readonly Stream innerStream;

    #region Properties

    public override bool CanRead => innerStream.CanRead;

    public override bool CanSeek => innerStream.CanSeek;

    public override bool CanWrite => innerStream.CanWrite;

    public override long Length => innerStream.Length;

    public override long Position
    {
        get => innerStream.Position;
        set => innerStream.Position = value;
    }

    public override int ReadTimeout
    {
        get => innerStream.ReadTimeout;
        set => innerStream.ReadTimeout = value;
    }

    public override bool CanTimeout => innerStream.CanTimeout;

    public override int WriteTimeout
    {
        get => innerStream.WriteTimeout;
        set => innerStream.WriteTimeout = value;
    }

    #endregion Properties

    protected DelegatingStream(Stream innerStream)
    {
        Debug.Assert(innerStream != null);
        this.innerStream = innerStream!;
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            innerStream.Dispose();
        }

        base.Dispose(disposing);
    }

#if NET
    public override async ValueTask DisposeAsync()
    {
        await base.DisposeAsync().ConfigureAwait(false);
        await innerStream.DisposeAsync().ConfigureAwait(false);
    }
#endif

    #region Read

    public override long Seek(long offset, SeekOrigin origin) => innerStream.Seek(offset, origin);

    public override int Read(byte[] buffer, int offset, int count) => innerStream.Read(buffer, offset, count);

#if NET
    public override int Read(Span<byte> buffer) => innerStream.Read(buffer);
#endif

    public override int ReadByte() => innerStream.ReadByte();

    public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) => innerStream.ReadAsync(buffer, offset, count, cancellationToken);

#if NET
    public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) => innerStream.ReadAsync(buffer, cancellationToken);
#endif

#if NET
    public override void CopyTo(Stream destination, int bufferSize) => innerStream.CopyTo(destination, bufferSize);
#endif

    public override Task CopyToAsync(Stream destination, int bufferSize, CancellationToken cancellationToken) => innerStream.CopyToAsync(destination, bufferSize, cancellationToken);

    #endregion Read

    #region Write

    public override void Flush() => innerStream.Flush();

    public override Task FlushAsync(CancellationToken cancellationToken) => innerStream.FlushAsync(cancellationToken);

    public override void SetLength(long value) => innerStream.SetLength(value);

    public override void Write(byte[] buffer, int offset, int count) => innerStream.Write(buffer, offset, count);

#if NET
    public override void Write(ReadOnlySpan<byte> buffer) => innerStream.Write(buffer);
#endif

    public override void WriteByte(byte value) => innerStream.WriteByte(value);

    public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) => innerStream.WriteAsync(buffer, offset, count, cancellationToken);

#if NET
    public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default) => innerStream.WriteAsync(buffer, cancellationToken);
#endif

    public override IAsyncResult BeginWrite(byte[] buffer, int offset, int count, AsyncCallback? callback, object? state) => innerStream.BeginWrite(buffer, offset, count, callback, state);

    public override void EndWrite(IAsyncResult asyncResult) => innerStream.EndWrite(asyncResult);

    #endregion Write
}
