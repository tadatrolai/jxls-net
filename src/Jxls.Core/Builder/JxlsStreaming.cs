using System.Collections.Generic;

namespace Jxls.Builder
{
    public class JxlsStreaming
    {
        public bool IsStreaming { get; }
        public ISet<string>? SheetNames { get; }
        public bool IsAutoDetect { get; }
        public int RowAccessWindowSize { get; private set; } = 100;
        public bool CompressTmpFiles { get; private set; }
        public bool UseSharedStringsTable { get; private set; }

        public static readonly JxlsStreaming StreamingOff = new(false, null, false);
        public static readonly JxlsStreaming StreamingOn = new(true, null, false);
        public static readonly JxlsStreaming AutoDetect = new(true, null, true);

        public static JxlsStreaming StreamingWithGivenSheets(ISet<string> sheetNames)
            => new(true, sheetNames, false);

        public static JxlsStreaming StreamingWithGivenSheets(params string[] sheetNames)
            => new(true, new HashSet<string>(sheetNames), false);

        private JxlsStreaming(bool streaming, ISet<string>? sheetNames, bool autoDetect)
        {
            IsStreaming = streaming;
            SheetNames = sheetNames;
            IsAutoDetect = autoDetect;
        }

        public JxlsStreaming WithOptions(int rowAccessWindowSize, bool compressTmpFiles, bool useSharedStringsTable)
        {
            return new JxlsStreaming(IsStreaming, SheetNames, IsAutoDetect)
            {
                RowAccessWindowSize = rowAccessWindowSize,
                CompressTmpFiles = compressTmpFiles,
                UseSharedStringsTable = useSharedStringsTable
            };
        }
    }
}
