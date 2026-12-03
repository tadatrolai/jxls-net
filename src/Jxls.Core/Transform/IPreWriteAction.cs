using Jxls.Common;

namespace Jxls.Transform
{
    public interface IPreWriteAction
    {
        void PreWrite(ITransformer transformer, IPublicContext context);
    }
}
