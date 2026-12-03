using System;
using System.Collections.Generic;
using Jxls.Common;
using Jxls.Logging;
using Jxls.Transform;

namespace Jxls.Command
{
    public class SheetNameGenerator : ICellRefGenerator
    {
        public const string ErrMsg = "Duplicate sheet name ";
        private readonly IList<string> _sheetNames;
        private readonly CellRef _startCellRef;
        private readonly HashSet<string> _usedSheetNames = new(StringComparer.Ordinal);

        public SheetNameGenerator(IList<string> sheetNames, CellRef startCellRef)
        {
            _sheetNames = sheetNames;
            _startCellRef = startCellRef;
        }

        public CellRef? GenerateCellRef(int index, IContext context, IJxlsLogger logger)
        {
            string? sheetName = index >= 0 && index < _sheetNames.Count ? _sheetNames[index] : null;
            object? builder = RunVar.GetRunVar(SafeSheetNameBuilderConstants.ContextVarName, context);
            if (builder is ISafeSheetNameBuilder b)
            {
                sheetName = b.CreateSafeSheetName(sheetName, index, logger);
            }
            else if (sheetName != null && !_usedSheetNames.Add(sheetName))
            {
                logger.Error(ErrMsg + sheetName);
                return null;
            }
            if (sheetName == null)
            {
                return null;
            }
            return new CellRef(sheetName, _startCellRef.Row, _startCellRef.Col);
        }
    }
}
