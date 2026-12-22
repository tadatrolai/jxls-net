using System;
using System.Text.RegularExpressions;
using Jxls.Common;
using NPOI.SS.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that evaluates JXLS expressions (e.g., <c>${title}</c>) inside
    /// Excel print headers and footers (Left / Center / Right) across all output sheets.
    /// Native Excel print tokens like <c>&amp;P</c>, <c>&amp;N</c>, <c>&amp;D</c> are preserved.
    /// </summary>
    public class HeaderFooterPreWriteAction : IPreWriteAction
    {
        private readonly string _expressionBegin;
        private readonly Regex _expressionRegex;

        public HeaderFooterPreWriteAction(string expressionBegin = "${", string expressionEnd = "}")
        {
            _expressionBegin = string.IsNullOrEmpty(expressionBegin) ? "${" : expressionBegin;
            string end = string.IsNullOrEmpty(expressionEnd) ? "}" : expressionEnd;
            _expressionRegex = new Regex(
                Regex.Escape(_expressionBegin) + "(.*?)" + Regex.Escape(end),
                RegexOptions.Compiled | RegexOptions.Singleline);
        }

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer || npoiTransformer.Workbook == null)
            {
                return;
            }

            IWorkbook workbook = npoiTransformer.Workbook;
            for (int i = 0; i < workbook.NumberOfSheets; i++)
            {
                ISheet sheet = workbook.GetSheetAt(i);
                EvaluateHeaderFooter(sheet.Header, context);
                EvaluateHeaderFooter(sheet.Footer, context);
            }
        }

        private void EvaluateHeaderFooter(IHeaderFooter? hf, IPublicContext context)
        {
            if (hf == null)
            {
                return;
            }

            if (!string.IsNullOrEmpty(hf.Left))
            {
                hf.Left = Substitute(hf.Left, context);
            }
            if (!string.IsNullOrEmpty(hf.Center))
            {
                hf.Center = Substitute(hf.Center, context);
            }
            if (!string.IsNullOrEmpty(hf.Right))
            {
                hf.Right = Substitute(hf.Right, context);
            }
        }

        private string Substitute(string text, IPublicContext context)
        {
            if (text.IndexOf(_expressionBegin, StringComparison.Ordinal) < 0)
            {
                return text;
            }

            return _expressionRegex.Replace(text, match =>
            {
                string expr = match.Groups[1].Value;
                object? val = context.Evaluate(expr);
                return val?.ToString() ?? string.Empty;
            });
        }
    }
}
