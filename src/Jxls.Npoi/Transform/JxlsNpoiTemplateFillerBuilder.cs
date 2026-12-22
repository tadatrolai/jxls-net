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
    }
}
