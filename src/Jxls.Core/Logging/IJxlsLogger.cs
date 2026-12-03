using System;
using Jxls.Common;

namespace Jxls.Logging
{
    public interface IJxlsLogger
    {
        void HandleEvaluationException(Exception e, string cell, string expression);
        void HandleFormulaException(Exception e, string cell, string formula);
        void HandleCellException(Exception e, string cell, IContext context);
        void HandleTransformException(Exception e, string sourceCell, string targetCell);
        void HandleUpdateRowHeightsException(Exception e, int sourceRow, int targetRow);
        void HandleSetObjectPropertyException(Exception e, object obj, string propertyName, string propertyValue);
        void HandleGetObjectPropertyException(Exception e, object obj, string propertyName);
        void HandleSheetNameChange(string invalidSheetName, string newSheetName);

        void Debug(string msg);
        void Info(string msg);
        void Warn(string msg);
        void Warn(Exception e, string msg);
        void Error(string msg);
        void Error(Exception e, string msg);
    }
}
