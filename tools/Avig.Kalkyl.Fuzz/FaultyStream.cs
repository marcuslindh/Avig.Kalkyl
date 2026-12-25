namespace Avig.Kalkyl.Fuzz;

/// <summary>What goes wrong with a <see cref="FaultyStream"/>.</summary>
internal enum StreamFault
{
    /// <summary>Nothing goes wrong, but a read gives a few bytes at a time, as a network does.</summary>
    Trickles,

    /// <summary>A read or write throws <see cref="IOException"/>: the disk is full, the network went away.</summary>
    Breaks,

    /// <summary>The caller cancels in the middle of a read or write.</summary>
    Cancels,
}

/// <summary>A stream that behaves as streams do when they are not a file on this computer.</summary>
internal sealed class FaultyStream : Stream
{
    private readonly Stream inner;
    private readonly StreamFault fault;
    private readonly bool seekable;
    private readonly long at;
    private readonly CancellationTokenSource? stop;

    /// <summary>Wraps a stream.</summary>
    /// <param name="inner">Where the bytes are.</param>
    /// <param name="fault">What goes wrong.</param>
    /// <param name="seekable">Whether the stream can seek.</param>
    /// <param name="at">At which read or write it goes wrong, counted from 0.</param>
    /// <param name="stop">What to cancel for <see cref="StreamFault.Cancels"/>.</param>
    public FaultyStream(Stream inner, StreamFault fault, bool seekable, long at, CancellationTokenSource? stop)
    {
        this.inner = inner;
        this.fault = fault;
        this.seekable = seekable;
        this.at = at;
        this.stop = stop;
    }

    /// <summary>How many reads and writes there were.</summary>
    public long Calls { get; private set; }

    public override bool CanRead => inner.CanRead;

    public override bool CanSeek => seekable;

    public override bool CanWrite => inner.CanWrite;

    public override long Length
    {
        get
        {
            CheckSeekable();

            return inner.Length;
        }
    }

    public override long Position
    {
        get
        {
            CheckSeekable();

            return inner.Position;
        }

        set
        {
            CheckSeekable();
            inner.Position = value;
        }
    }

    public override void Flush()
    {
        inner.Flush();
    }

    public override int Read(byte[] buffer, int offset, int count)
    {
        return Read(buffer.AsSpan(offset, count));
    }

    public override int Read(Span<byte> buffer)
    {
        Next(CancellationToken.None);

        if (fault == StreamFault.Trickles)
        {
            buffer = buffer[..Math.Min(buffer.Length, (int)(1 + (Calls % 7)))];
        }

        return inner.Read(buffer);
    }

    public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken)
    {
        return ReadAsync(buffer.AsMemory(offset, count), cancellationToken).AsTask();
    }

    public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
    {
        Next(cancellationToken);

        if (fault == StreamFault.Trickles)
        {
            buffer = buffer[..Math.Min(buffer.Length, (int)(1 + (Calls % 7)))];
        }

        return inner.ReadAsync(buffer, CancellationToken.None);
    }

    public override long Seek(long offset, SeekOrigin origin)
    {
        CheckSeekable();

        return inner.Seek(offset, origin);
    }

    public override void SetLength(long value)
    {
        CheckSeekable();
        inner.SetLength(value);
    }

    public override void Write(byte[] buffer, int offset, int count)
    {
        Write(buffer.AsSpan(offset, count));
    }

    public override void Write(ReadOnlySpan<byte> buffer)
    {
        Next(CancellationToken.None);
        inner.Write(buffer);
    }

    public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken)
    {
        return WriteAsync(buffer.AsMemory(offset, count), cancellationToken).AsTask();
    }

    public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
    {
        Next(cancellationToken);

        return inner.WriteAsync(buffer, CancellationToken.None);
    }

    private void Next(CancellationToken cancellationToken)
    {
        long call = Calls;
        Calls++;

        // A stream that broke stays broken.
        if (fault == StreamFault.Breaks && call >= at)
        {
            throw new IOException("The stream broke.");
        }

        if (fault == StreamFault.Cancels && call == at)
        {
            stop?.Cancel();
        }

        cancellationToken.ThrowIfCancellationRequested();
    }

    private void CheckSeekable()
    {
        if (seekable == false)
        {
            throw new NotSupportedException("The stream cannot seek.");
        }
    }
}
