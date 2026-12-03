using System;
using Jxls.Common;

namespace Jxls.Logging
{
    public class ConsoleJxlsLogger : IJxlsLogger
    {
        public virtual void HandleEvaluationException(Exception e, string cell, string expression)
            => Error(e, $"Failed to evaluate expression '{expression}' at cell '{cell}': {e.Message}");

        public virtual void HandleFormulaException(Exception e, string cell, string formula)
            => Error(e, $"Failed to process formula '{formula}' at cell '{cell}': {e.Message}");

        public virtual void HandleCellException(Exception e, string cell, IContext context)
            => Error(e, $"Failed to transform cell '{cell}': {e.Message}");

        public virtual void HandleTransformException(Exception e, string sourceCell, string targetCell)
            => Error(e, $"Failed to transform cell '{sourceCell}' to '{targetCell}': {e.Message}");

        public virtual void HandleUpdateRowHeightsException(Exception e, int sourceRow, int targetRow)
            => Error(e, $"Failed to update row height from {sourceRow} to {targetRow}: {e.Message}");

        public virtual void HandleSetObjectPropertyException(Exception e, object obj, string propertyName, string propertyValue)
            => Error(e, $"Failed to set property '{propertyName}' to '{propertyValue}' on '{obj}': {e.Message}");

        public virtual void HandleGetObjectPropertyException(Exception e, object obj, string propertyName)
            => Error(e, $"Failed to get property '{propertyName}' on '{obj}': {e.Message}");

        public virtual void HandleSheetNameChange(string invalidSheetName, string newSheetName)
            => Warn($"Sheet name '{invalidSheetName}' is invalid and was changed to '{newSheetName}'.");

        public virtual void Debug(string msg) => Console.WriteLine($"[DEBUG] {msg}");
        public virtual void Info(string msg) => Console.WriteLine($"[INFO] {msg}");
        public virtual void Warn(string msg) => Console.Error.WriteLine($"[WARN] {msg}");
        public virtual void Warn(Exception e, string msg) => Console.Error.WriteLine($"[WARN] {msg} - {e}");
        public virtual void Error(string msg) => Console.Error.WriteLine($"[ERROR] {msg}");
        public virtual void Error(Exception e, string msg) => Console.Error.WriteLine($"[ERROR] {msg} - {e}");
    }
}
