using Jxls.Area;
using Jxls.Transform;

namespace Jxls.Formula
{
    public interface IFormulaProcessor
    {
        void ProcessAreaFormulas(ITransformer transformer, IArea area);
    }
}
