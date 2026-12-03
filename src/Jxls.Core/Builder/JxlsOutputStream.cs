using System;
using System.IO;

namespace Jxls.Builder
{
    public class JxlsOutputStream : IJxlsOutput
    {
        private readonly Func<Stream> _streamFactory;

        public JxlsOutputStream(Stream stream)
        {
            if (stream == null) throw new ArgumentNullException(nameof(stream));
            _streamFactory = () => stream;
        }

        public JxlsOutputStream(Func<Stream> streamFactory)
        {
            _streamFactory = streamFactory ?? throw new ArgumentNullException(nameof(streamFactory));
        }

        public Stream GetOutputStream() => _streamFactory();
    }
}
