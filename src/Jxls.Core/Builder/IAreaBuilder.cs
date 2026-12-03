using System.Collections.Generic;
using Jxls.Area;
using Jxls.Transform;

namespace Jxls.Builder
{
    public interface IAreaBuilder
    {
        List<IArea> Build(ITransformer transformer, bool clearTemplateCells);
    }
}
