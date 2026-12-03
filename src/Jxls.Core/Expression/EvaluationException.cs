using System;

namespace Jxls.Expression
{
    public class EvaluationException : Exception
    {
        public EvaluationException() { }
        public EvaluationException(string message) : base(message) { }
        public EvaluationException(string message, Exception? innerException) : base(message, innerException) { }
        public EvaluationException(Exception innerException) : base(innerException.Message, innerException) { }
    }
}
