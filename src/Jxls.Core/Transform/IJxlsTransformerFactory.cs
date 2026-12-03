using System.Collections.Generic;
using System.IO;
using Jxls.Builder;
using Jxls.Logging;

namespace Jxls.Transform
{
    public interface IJxlsTransformerFactory
    {
        ITransformer Create(
            Stream template,
            Stream outputStream,
            JxlsStreaming streaming,
            IList<ITemplateProcessor> templatePreprocessors,
            IJxlsLogger logger);
    }
}
