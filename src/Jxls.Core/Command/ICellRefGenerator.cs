using Jxls.Common;
using Jxls.Logging;

namespace Jxls.Command
{
    public interface ICellRefGenerator
    {
        CellRef? GenerateCellRef(int index, IContext context, IJxlsLogger logger);
    }
}
