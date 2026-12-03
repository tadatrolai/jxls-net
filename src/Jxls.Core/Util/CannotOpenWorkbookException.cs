using System;
using Jxls.Common;

namespace Jxls.Util
{
    public class CannotOpenWorkbookException : JxlsException
    {
        public CannotOpenWorkbookException() { }
        public CannotOpenWorkbookException(Exception innerException) : base("Cannot open workbook.", innerException) { }
        public CannotOpenWorkbookException(string message, Exception innerException) : base(message, innerException) { }
    }
}
