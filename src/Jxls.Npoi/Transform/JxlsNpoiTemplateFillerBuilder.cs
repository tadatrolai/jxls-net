using Jxls.Builder;
using Jxls.Command.Npoi;
using Jxls.Common;

namespace Jxls.Transform.Npoi
{
    public class JxlsNpoiTemplateFillerBuilder : JxlsTemplateFillerBuilder<JxlsNpoiTemplateFillerBuilder>
    {
        public JxlsNpoiTemplateFillerBuilder()
        {
            WithLogger(new PoiExceptionLogger());
            WithTransformerFactory(new NpoiTransformerFactory());
            WithCommand(ImageCommand.CommandName, typeof(ImageCommand));
            WithCommand(MergeCellsCommand.CommandName, typeof(MergeCellsCommand));
            WithCommand(AutoRowHeightCommand.CommandName, typeof(AutoRowHeightCommand));
            WithCommand(AreaColumnMergeCommand.CommandName, typeof(AreaColumnMergeCommand));
            WithCommand(PageBreakCommand.CommandName, typeof(PageBreakCommand));
            WithSheetCreator(new NpoiSheetCreator());
        }

        public static JxlsNpoiTemplateFillerBuilder NewInstance()
            => new();

        public JxlsNpoiTemplateFillerBuilder WithExceptionThrower()
            => WithLogger(new PoiExceptionThrower());

        public JxlsNpoiTemplateFillerBuilder WithCellStyleGeneralEnsurer()
            => WithTemplatePreprocessor(new CellStyleGeneralEnsurer());

        /// <summary>
        /// Evaluates <c>${...}</c> expressions inside print headers and footers across all output sheets before saving.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithHeaderFooterEvaluation()
            => WithPreWriteAction(new HeaderFooterPreWriteAction(ExpressionNotationBegin, ExpressionNotationEnd));

        /// <summary>
        /// Automatically sets each sheet's print area to cover all populated rows and columns.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithAutoPrintArea(bool fitToOnePageWide = false)
            => WithPreWriteAction(new PrintSetupPreWriteAction(autoPrintArea: true, fitToOnePageWide: fitToOnePageWide));

        /// <summary>
        /// Configures repeating print header rows (0-based inclusive) across all output sheets.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithRepeatingRows(int firstRowIndex, int lastRowIndex, bool autoPrintArea = false)
            => WithPreWriteAction(new PrintSetupPreWriteAction(autoPrintArea: autoPrintArea, repeatingFirstRow: firstRowIndex, repeatingLastRow: lastRowIndex));

        /// <summary>
        /// Applies password protection to all output sheets (or only the specified sheet names).
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithSheetProtection(string password, params string[] sheetNames)
            => WithPreWriteAction(new ProtectionPreWriteAction(password, sheetNames));
    }
}
