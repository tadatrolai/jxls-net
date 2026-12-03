using System.IO;

namespace Jxls.Builder
{
    public interface IJxlsOutput
    {
        Stream GetOutputStream();
    }
}
