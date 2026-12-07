using System;
using System.IO;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>
    /// Wraps a forward-only stream and reports how many bytes were written as its Position.
    /// .NET Framework's ZipArchive reads Position even on non-seekable streams; this keeps it working there
    /// (for example on an ASP.NET response stream).
    /// </summary>
    internal sealed class PositionCountingStream : Stream
    {
        private readonly Stream _inner;
        private readonly bool _leaveOpen;
        private long _written;

        public PositionCountingStream(Stream inner, bool leaveOpen)
        {
            _inner = inner;
            _leaveOpen = leaveOpen;
        }

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => _written;
            set => throw new NotSupportedException();
        }

        public override void Write(byte[] buffer, int offset, int count)
        {
            _inner.Write(buffer, offset, count);
            _written += count;
        }

        public override void WriteByte(byte value)
        {
            _inner.WriteByte(value);
            _written++;
        }

        public override void Flush() => _inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            if (disposing && !_leaveOpen)
            {
                _inner.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
