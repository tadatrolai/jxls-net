using System;
using Jxls.Logging;

namespace Jxls.Common
{
    public class PoiExceptionThrower : IJxlsLogger
    {
        public virtual void HandleCellException(Exception e, string cell, IContext context)
            => throw new JxlsException($"Failed to write a cell with {cell}", e);

        public virtual void HandleFormulaException(Exception e, string cell, string formula)
            => throw new JxlsException($"Failed to set formula \"{formula}\" into cell {cell}", e);

        public virtual void HandleTransformException(Exception e, string sourceCell, string targetCell)
            => throw new JxlsException($"Failed to transform {sourceCell} into {targetCell}\n{e.Message}", e);

        public virtual void HandleUpdateRowHeightsException(Exception e, int sourceRow, int targetRow)
            => throw new JxlsException($"Failed to update row height for source row {sourceRow} and target row {targetRow}", e);

        public virtual void HandleEvaluationException(Exception e, string cell, string expression)
            => throw new JxlsException($"Failed to evaluate collection expression \"{expression}\" in each command at {cell}", e);

        public virtual void HandleGetObjectPropertyException(Exception e, object obj, string propertyName)
            => throw new JxlsException($"Failed to get property '{propertyName}' of object {obj}", e);

        public virtual void HandleSetObjectPropertyException(Exception e, object obj, string propertyName, string propertyValue)
            => throw new JxlsException($"Failed to set property '{propertyName}' to value '{propertyValue}' for object {obj}", e);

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
            => throw new JxlsException(msg);

        public virtual void Error(Exception e, string msg)
            => throw new JxlsException(msg, e);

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
