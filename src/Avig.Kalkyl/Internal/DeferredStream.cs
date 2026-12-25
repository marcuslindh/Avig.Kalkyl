namespace Avig.Kalkyl.Internal;

/// <summary>
/// The stream the streaming writer's zip goes into. Until <see cref="Decide"/> it keeps what is
/// written; then it either passes everything on to the output, or keeps all of it in memory, for a
/// package that is encrypted as a whole when it is finished.
/// </summary>
internal sealed class DeferredStream : Stream
{
    private readonly Stream output;
    private readonly MemoryStream buffer = new();
    private bool decided;
    private bool passThrough;
    private long written;

    public DeferredStream(Stream output)
    {
        this.output = output;
    }

    /// <summary>Whether a write to the output failed. What is in the output then is part of a file, and nothing can finish it.</summary>
    public bool Broken { get; private set; }

    /// <summary>The package kept in memory, for encryption.</summary>
    public byte[] Kept => buffer.ToArray();

    public override bool CanRead => false;

    public override bool CanSeek => false;

    public override bool CanWrite => true;

    public override long Length => written;

    public override long Position
    {
        get => written;
        set => throw new NotSupportedException();
    }

    /// <summary>Chooses once: pass on to the output, or keep everything in memory. What was kept so far is passed on when passing.</summary>
    public void Decide(bool keepInMemory)
    {
        if (decided == true)
        {
            return;
        }

        decided = true;
        passThrough = keepInMemory == false;

        if (passThrough == true && buffer.Length > 0)
        {
            Broken = true;
            buffer.Position = 0;
            buffer.CopyTo(output);
            buffer.SetLength(0);
            Broken = false;
        }
    }

    public override void Write(byte[] buffer, int offset, int count)
    {
        Write(buffer.AsSpan(offset, count));
    }

    public override void Write(ReadOnlySpan<byte> buffer)
    {
        written += buffer.Length;

        if (passThrough == true)
        {
            Broken = true;
            output.Write(buffer);
            Broken = false;

            return;
        }

        this.buffer.Write(buffer);
    }

    public override async ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
    {
        written += buffer.Length;

        if (passThrough == true)
        {
            Broken = true;
            await output.WriteAsync(buffer, cancellationToken);
            Broken = false;

            return;
        }

        await this.buffer.WriteAsync(buffer, cancellationToken);
    }

    public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken)
    {
        return WriteAsync(buffer.AsMemory(offset, count), cancellationToken).AsTask();
    }

    public override void Flush()
    {
        if (passThrough == true)
        {
            output.Flush();
        }
    }

    public override Task FlushAsync(CancellationToken cancellationToken)
    {
        if (passThrough == true)
        {
            return output.FlushAsync(cancellationToken);
        }

        return Task.CompletedTask;
    }

    public override int Read(byte[] buffer, int offset, int count)
    {
        throw new NotSupportedException();
    }

    public override long Seek(long offset, SeekOrigin origin)
    {
        throw new NotSupportedException();
    }

    public override void SetLength(long value)
    {
        throw new NotSupportedException();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing == true)
        {
            buffer.Dispose();
        }

        base.Dispose(disposing);
    }
}
