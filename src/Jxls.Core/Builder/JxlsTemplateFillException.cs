using System;

namespace Jxls.Builder
{
    public class JxlsTemplateFillException : Exception
    {
        public JxlsTemplateFillException(Exception ex) : base(ex.Message, ex) { }
        public JxlsTemplateFillException(string message, Exception ex) : base(message, ex) { }
    }
}
