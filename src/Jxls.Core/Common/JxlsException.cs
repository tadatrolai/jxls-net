using System;

namespace Jxls.Common
{
    public class JxlsException : Exception
    {
        public JxlsException() { }
        public JxlsException(string message) : base(message) { }
        public JxlsException(string message, Exception? innerException) : base(message, innerException) { }
        public JxlsException(Exception innerException) : base(innerException.Message, innerException) { }
    }
}
