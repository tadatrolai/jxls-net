using Jxls.Builder;
using Jxls.Logging;

namespace Jxls.Transform
{
    public interface ITemplateProcessor
    {
        void Process(object template, JxlsStreaming streaming, IJxlsLogger logger);
    }
}
