using System;
using System.Collections.Generic;
using Jxls.Common;
using Jxls.Logging;
using Jxls.Transform;

namespace Jxls.Command
{
    public class DynamicSheetNameGenerator : ICellRefGenerator
    {
        private readonly string _sheetNameExpression;
        private readonly CellRef _startCellRef;
        private readonly HashSet<string> _usedSheetNames = new(StringComparer.Ordinal);

        public DynamicSheetNameGenerator(string sheetNameExpression, CellRef startCellRef)
        {
            _sheetNameExpression = sheetNameExpression;
            _startCellRef = startCellRef;
        }

        public CellRef? GenerateCellRef(int index, IContext context, IJxlsLogger logger)
        {
            object? r = context.Evaluate(_sheetNameExpression);
            if (r is not string sheetName)
            {
                return null;
            }
            bool safeName = false;
            object? builder = RunVar.GetRunVar(SafeSheetNameBuilderConstants.ContextVarName, context);
            if (builder is ISafeSheetNameBuilder sBuilder)
            {
                sheetName = sBuilder.CreateSafeSheetName(sheetName, index, logger);
                safeName = true;
            }
            if (sheetName == null)
            {
                return null;
            }
            if (!safeName && !_usedSheetNames.Add(sheetName))
            {
                for (int i = 1; ; i++)
                {
                    string newName = $"{sheetName}({i})";
                    if (_usedSheetNames.Add(newName))
                    {
                        sheetName = newName;
                        break;
                    }
                }
            }
            return new CellRef(sheetName, _startCellRef.Row, _startCellRef.Col);
        }
    }
}
