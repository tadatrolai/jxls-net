using System;
using Jxls.Common;

namespace Jxls.Builder.Xls
{
    public class JxlsCommentException : JxlsException
    {
        public JxlsCommentException(string msg) : base(msg) { }
        public JxlsCommentException(string msg, Exception cause) : base(msg, cause) { }
    }
}
