using System;
using Jxls.Common;

namespace Jxls.Util
{
    public class JxlsPropertyException : JxlsException
    {
        public bool IsWrite { get; }
        public bool IsRead => !IsWrite;

        public JxlsPropertyException(string message, bool write, Exception innerException)
            : base(message, innerException)
        {
            IsWrite = write;
        }
    }
}
