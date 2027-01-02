using System;
using Jxls.Builder;
using Jxls.Command.Npoi;
using Jxls.Common;

namespace Jxls.Transform.Npoi
{
    public class JxlsNpoiTemplateFillerBuilder : JxlsTemplateFillerBuilder<JxlsNpoiTemplateFillerBuilder>
    {
        private readonly NpoiTransformerFactory _transformerFactory = new();

        public JxlsNpoiTemplateFillerBuilder()
        {
            WithLogger(new PoiExceptionLogger());
            WithTransformerFactory(_transformerFactory);
            WithCommand(ImageCommand.CommandName, typeof(ImageCommand));
            WithCommand(MergeCellsCommand.CommandName, typeof(MergeCellsCommand));
            WithCommand(AutoRowHeightCommand.CommandName, typeof(AutoRowHeightCommand));
            WithCommand(AreaColumnMergeCommand.CommandName, typeof(AreaColumnMergeCommand));
            WithCommand(PageBreakCommand.CommandName, typeof(PageBreakCommand));
            WithCommand(CommentCommand.CommandName, typeof(CommentCommand));
            WithCommand(StyleCommand.CommandName, typeof(StyleCommand));
            WithCommand(ValidationCommand.CommandName, typeof(ValidationCommand));
            WithCommand(SparklineCommand.CommandName, typeof(SparklineCommand));
            WithCommand(HtmlCommand.CommandName, typeof(HtmlCommand));
            WithPreWriteAction(new SparklinePreWriteAction());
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

        /// <summary>
        /// Applies a cross-platform diagonal text watermark (pure managed PNG, zero <c>System.Drawing</c> dependency)
        /// to all output sheets (or only the specified sheet names). Supports <c>${expr}</c> interpolation.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithWatermark(string text, byte opacity = 48, params string[] sheetNames)
            => WithPreWriteAction(new WatermarkPreWriteAction(text, opacity, sheetNames: sheetNames));

        /// <summary>
        /// Applies a custom PNG background watermark image to all output sheets (or only the specified sheet names).
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithWatermark(byte[] pngImageBytes, params string[] sheetNames)
            => WithPreWriteAction(new WatermarkPreWriteAction(pngImageBytes, sheetNames));

        /// <summary>
        /// Enables an Excel AutoFilter starting at <paramref name="headerRowIndex"/> (0-based) and extending
        /// to the last populated row across all output sheets (or only the specified sheet names).
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithAutoFilter(int headerRowIndex = 0, params string[] sheetNames)
            => WithPreWriteAction(new AutoFilterPreWriteAction(headerRowIndex, sheetNames));

        /// <summary>
        /// Enables an Excel AutoFilter using an explicit cell range (e.g. <c>"A1:E20"</c>) across all output sheets
        /// (or only the specified sheet names).
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithAutoFilter(string rangeRef, params string[] sheetNames)
            => WithPreWriteAction(new AutoFilterPreWriteAction(rangeRef, sheetNames));

        /// <summary>
        /// Sets the password used to decrypt a password-protected <c>.xlsx</c> template workbook.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithTemplatePassword(string password)
        {
            _transformerFactory.TemplatePassword = password;
            return this;
        }

        /// <summary>
        /// Encrypts the generated <c>.xlsx</c> output workbook with <paramref name="password"/> using
        /// OOXML Agile (AES) or Standard encryption so Microsoft Excel prompts for a password on open.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithEncryption(string password, bool useAgileEncryption = true)
        {
            _transformerFactory.OutputPassword = password;
            _transformerFactory.UseAgileEncryption = useAgileEncryption;
            return this;
        }

        /// <summary>
        /// Automatically sizes columns using a pure-managed character-metric width estimator (zero
        /// <c>System.Drawing</c> / SkiaSharp dependency; works identically on Windows, Linux, and Docker).
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithAutoFitColumns(
            double minWidthChars = 8.0,
            double maxWidthChars = 60.0,
            double paddingChars = 2.5,
            params string[] sheetNames)
            => WithPreWriteAction(new AutoFitColumnsPreWriteAction(minWidthChars, maxWidthChars, paddingChars, sheetNames));

        /// <summary>
        /// Sets OOXML Core, Extended, and Custom document properties (Title, Author, Company, Custom key-values)
        /// on the generated <c>.xlsx</c> workbook.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithDocumentProperties(Action<JxlsDocumentProperties> configure)
        {
            if (configure == null) throw new ArgumentNullException(nameof(configure));
            var props = new JxlsDocumentProperties();
            configure(props);
            return WithPreWriteAction(new DocumentPropertiesPreWriteAction(props));
        }
    }
}
