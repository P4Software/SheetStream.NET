#if !NET8_0_OR_GREATER
using System;
using System.IO;

namespace SheetStream.Internal
{
    /// <summary>
    /// An output that cannot seek, such as the response of a web request, with a position that counts what was written. The zip
    /// classes of .NET Framework ask for the position even when they only write forward, and such streams refuse to tell it.
    /// </summary>
    internal sealed class ForwardOnlyStream : Stream
    {
        private readonly Stream _inner;
        private long _written;

        public ForwardOnlyStream(Stream inner) => _inner = inner;

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => _written; set => throw new NotSupportedException(); }
        public override void Flush() => _inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count)
        {
            _inner.Write(buffer, offset, count);
            _written += count;
        }
    }
}
#endif
