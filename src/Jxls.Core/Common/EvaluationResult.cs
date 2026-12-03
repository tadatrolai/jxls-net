namespace Jxls.Common
{
    public class EvaluationResult
    {
        public object? Result { get; }
        public bool IsSetTargetCellType { get; }

        public EvaluationResult(object? result, bool setTargetCellType = false)
        {
            Result = result;
            IsSetTargetCellType = setTargetCellType;
        }
    }
}
