using System;
using System.IO;

namespace Jxls.Builder
{
    public class JxlsOutputFile : IJxlsOutput
    {
        private readonly string _filePath;
        private FileStream? _stream;

        public JxlsOutputFile(string filePath)
        {
            _filePath = filePath ?? throw new ArgumentNullException(nameof(filePath));
        }

        public JxlsOutputFile(FileInfo fileInfo)
            : this(fileInfo?.FullName ?? throw new ArgumentNullException(nameof(fileInfo)))
        {
        }

        public Stream GetOutputStream()
        {
            if (_stream == null)
            {
                string? dir = Path.GetDirectoryName(_filePath);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }
                _stream = File.Create(_filePath);
            }
            return _stream;
        }
    }
}
