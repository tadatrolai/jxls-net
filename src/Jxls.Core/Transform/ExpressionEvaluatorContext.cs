using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using Jxls.Builder;
using Jxls.Common;
using Jxls.Expression;

namespace Jxls.Transform
{
    public class ExpressionEvaluatorContext
    {
        private const string ExpressionPart = "(.+?)";

        private readonly IExpressionEvaluatorFactory _expressionEvaluatorFactory;
        private readonly string _expressionNotationBegin;
        private readonly string _expressionNotationEnd;
        private readonly Regex _expressionNotationPattern;
        private IExpressionEvaluator? _expressionEvaluator;

        public ExpressionEvaluatorContext(
            IExpressionEvaluatorFactory expressionEvaluatorFactory,
            string? expressionNotationBegin,
            string? expressionNotationEnd)
        {
            _expressionEvaluatorFactory = expressionEvaluatorFactory ?? throw new ArgumentNullException(nameof(expressionEvaluatorFactory));
            _expressionNotationBegin = expressionNotationBegin ?? JxlsTemplateFillerBuilder.DefaultExpressionBegin;
            _expressionNotationEnd = expressionNotationEnd ?? JxlsTemplateFillerBuilder.DefaultExpressionEnd;
            _expressionNotationPattern = new Regex(
                Regex.Escape(_expressionNotationBegin) + ExpressionPart + Regex.Escape(_expressionNotationEnd),
                RegexOptions.Compiled);
        }

        public IExpressionEvaluator GetExpressionEvaluator()
            => _expressionEvaluator ??= _expressionEvaluatorFactory.CreateExpressionEvaluator(null);

        public IExpressionEvaluator GetExpressionEvaluator(string? expression)
            => _expressionEvaluatorFactory.CreateExpressionEvaluator(expression);

        public EvaluationResult? EvaluateRawExpression(string rawExpression, IDictionary<string, object?> data)
        {
            var sb = new StringBuilder();
            int beginExpressionLength = _expressionNotationBegin.Length;
            int endExpressionLength = _expressionNotationEnd.Length;
            var matches = _expressionNotationPattern.Matches(rawExpression);
            var evaluator = GetExpressionEvaluator();

            object? lastMatchEvalResult = null;
            int matchCount = 0;
            int lastAppendIndex = 0;
            int endOffset = 0;

            foreach (Match match in matches)
            {
                matchCount++;
                endOffset = match.Index + match.Length;
                sb.Append(rawExpression, lastAppendIndex, match.Index - lastAppendIndex);
                string matchedString = match.Value;
                string expression = matchedString.Substring(
                    beginExpressionLength,
                    matchedString.Length - beginExpressionLength - endExpressionLength);
                lastMatchEvalResult = evaluator.Evaluate(expression, data);
                sb.Append(lastMatchEvalResult != null ? lastMatchEvalResult.ToString() : string.Empty);
                lastAppendIndex = endOffset;
            }

            string lastStringResult = lastMatchEvalResult != null ? (lastMatchEvalResult.ToString() ?? string.Empty) : string.Empty;
            bool isAppendTail = matchCount == 1 && endOffset < rawExpression.Length;
            if (matchCount > 1 || isAppendTail)
            {
                sb.Append(rawExpression, lastAppendIndex, rawExpression.Length - lastAppendIndex);
                return new EvaluationResult(sb.ToString());
            }
            if (matchCount == 1)
            {
                if (sb.Length > lastStringResult.Length)
                {
                    return new EvaluationResult(sb.ToString());
                }
                return new EvaluationResult(lastMatchEvalResult, setTargetCellType: true);
            }
            return new EvaluationResult(rawExpression);
        }
    }
}
