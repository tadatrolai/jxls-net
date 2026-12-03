using Jxls.Logging;

namespace Jxls.Transform
{
    public static class SafeSheetNameBuilderConstants
    {
        public const string ContextVarName = "SafeSheetNameBuilder";
    }

    public interface ISafeSheetNameBuilder
    {
        string CreateSafeSheetName(string? givenSheetName, int index, IJxlsLogger logger);
    }
}
