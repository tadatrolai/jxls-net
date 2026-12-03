using System;
using Jxls.Logging;

namespace Jxls.Common
{
    public class PoiExceptionLogger : IJxlsLogger
    {
        public virtual void HandleCellException(Exception e, string cell, IContext context)
            => Error(e, $"Failed to write a cell with {cell}");

        public virtual void HandleFormulaException(Exception e, string cell, string formula)
            => Error(e, $"Failed to set formula = {formula} into cell = {cell}");

        public virtual void HandleTransformException(Exception e, string sourceCell, string targetCell)
            => Error(e, $"Failed to transform {sourceCell} into {targetCell}");

        public virtual void HandleUpdateRowHeightsException(Exception e, int sourceRow, int targetRow)
            => Error(e, $"Failed to update row height for src row={sourceRow} and target row={targetRow}");

        public virtual void HandleEvaluationException(Exception e, string cell, string expression)
            => Warn(e, $"Failed to evaluate collection expression {expression}");

        public virtual void HandleGetObjectPropertyException(Exception e, object obj, string propertyName)
            => Warn(e, $"Failed to get property '{propertyName}' of object {obj}");

        public virtual void HandleSetObjectPropertyException(Exception e, object obj, string propertyName, string propertyValue)
            => Warn(e, $"Failed to set property '{propertyName}' to value '{propertyValue}' for object {obj}");

        public virtual void HandleSheetNameChange(string invalidSheetName, string newSheetName)
            => Info($"Change invalid sheet name {invalidSheetName} to {newSheetName}");

        public virtual void Debug(string msg)
        {
        }

        public virtual void Info(string msg)
            => Console.WriteLine($"JXLS [INFO] {msg}");

        public virtual void Warn(string msg)
            => Write("WARN", msg, null);

        public virtual void Warn(Exception e, string msg)
            => Write("WARN", msg, e);

        public virtual void Error(string msg)
            => Write("ERROR", msg, null);

        public virtual void Error(Exception e, string msg)
            => Write("ERROR", msg, e);

        protected virtual void Write(string level, string msg, Exception? e)
        {
            Console.Error.WriteLine($"JXLS [{level}] {msg}");
            if (e != null)
            {
                Console.Error.WriteLine(e);
            }
        }
    }
}
