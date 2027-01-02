using System;
using System.Security.Cryptography.X509Certificates;
using Jxls.Builder;
using Jxls.Command.Npoi;
using Jxls.Common;
using Jxls.Npoi.Calculation;
using Jxls.Npoi.Export;
using Jxls.Npoi.Security;
using Jxls.Npoi.Template;

namespace Jxls.Transform.Npoi
{
    public class JxlsNpoiTemplateFillerBuilder : JxlsTemplateFillerBuilder<JxlsNpoiTemplateFillerBuilder>
    {
        private readonly NpoiTransformerFactory _transformerFactory = new();
        private FormulaEvaluationOptions? _formulaEvaluationOptions;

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
            WithCommand(ChartCommand.CommandName, typeof(ChartCommand));
            WithCommand(FormatCommand.CommandName, typeof(FormatCommand));
            WithCommand(CheckboxCommand.CommandName, typeof(CheckboxCommand));
            WithCommand(PivotCommand.CommandName, typeof(PivotCommand));
            WithCommand(LockCommand.CommandName, typeof(LockCommand));
            WithCommand(HyperlinkCommand.CommandName, typeof(HyperlinkCommand));
            WithCommand(ShapeCommand.CommandName, typeof(ShapeCommand));
            WithCommand(SubtotalCommand.CommandName, typeof(SubtotalCommand));
            WithCommand(ThreadedCommentCommand.CommandName, typeof(ThreadedCommentCommand));
            WithCommand(TableCommand.CommandName, typeof(TableCommand));
            WithCommand(SlicerCommand.CommandName, typeof(SlicerCommand));
            WithCommand(FormControlCommand.CommandName, typeof(FormControlCommand));
            WithCommand(IncludeCommand.CommandName, typeof(IncludeCommand));
            WithPreWriteAction(new SparklinePreWriteAction());
            WithPreWriteAction(new TablePreWriteAction());
            WithPreWriteAction(new SlicerPreWriteAction());
            WithPreWriteAction(new FormControlPreWriteAction());
            WithPreWriteAction(new ChartPreWriteAction());
            WithPreWriteAction(new FormatPreWriteAction());
            WithPreWriteAction(new PivotPreWriteAction());
            WithPreWriteAction(new ShapePreWriteAction());
            WithPreWriteAction(new SubtotalPreWriteAction());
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
        /// Automatically adjusts column widths and wrapped row heights across output sheets using
        /// <see cref="PureManagedAutoFitEngine"/> (100% pure managed, works on Linux/Docker without libgdiplus).
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithPureManagedAutoFit(AutoFitOptions? options = null, params string[] sheetNames)
            => WithPreWriteAction(new AutoFitPreWriteAction(options, sheetNames));

        /// <summary>
        /// Registers an <see cref="ISubTemplateResolver"/> used by <c>jx:include</c> commands during template fill.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithSubTemplateResolver(ISubTemplateResolver resolver)
        {
            _transformerFactory.SubTemplateResolver = resolver ?? throw new ArgumentNullException(nameof(resolver));
            return this;
        }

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

        /// <summary>
        /// Evaluates Excel formulas in-process (including modern polyfills like <c>XLOOKUP</c>, <c>IFS</c>,
        /// <c>TEXTJOIN</c>, <c>SWITCH</c>, <c>IFNA</c>, <c>MAXIFS</c>, <c>MINIFS</c> and custom UDFs)
        /// before saving the workbook so cached values are accurate without Microsoft Excel installed.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithFormulaEvaluation(Action<FormulaEvaluationOptions>? configure = null)
        {
            bool firstRegistration = _formulaEvaluationOptions == null;
            _formulaEvaluationOptions ??= new FormulaEvaluationOptions();
            configure?.Invoke(_formulaEvaluationOptions);
            if (firstRegistration)
            {
                WithPreWriteAction(new FormulaEvaluationPreWriteAction(_formulaEvaluationOptions));
            }
            return this;
        }

        /// <summary>
        /// Registers a custom C# User-Defined Function (UDF) callable from workbook formulas (e.g. <c>=TAX_VN(B2)</c>)
        /// and enables in-process formula evaluation.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithCustomFunction(string name, Func<object?[], object?> implementation)
            => WithFormulaEvaluation(opt => opt.RegisterFunction(name, implementation));

        /// <summary>
        /// Neutralizes Excel/CSV Formula Injection (CWE-1236 / DDE payloads) in string cells without altering
        /// legitimate template formula cells.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithFormulaInjectionProtection(
            FormulaInjectionMode mode = FormulaInjectionMode.EscapeWithSingleQuote,
            Action<FormulaInjectionOptions>? configure = null)
        {
            var opt = new FormulaInjectionOptions { Mode = mode };
            configure?.Invoke(opt);
            return WithPreWriteAction(new SecuritySanitizationPreWriteAction(formulaOptions: opt));
        }

        /// <summary>
        /// Automatically redacts Personally Identifiable Information (emails, phone numbers, credit cards,
        /// national IDs, or custom regex rules) in string cells before writing the output workbook.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithPiiRedaction(Action<PiiRedactionOptions>? configure = null)
        {
            var opt = new PiiRedactionOptions();
            configure?.Invoke(opt);
            return WithPreWriteAction(new SecuritySanitizationPreWriteAction(piiOptions: opt));
        }

        /// <summary>
        /// Configures Excel worksheet view properties (tab color, gridlines, zoom, visibility,
        /// formula display, RTL, active tab) across all sheets or only the specified sheet names.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithSheetView(Action<SheetViewOptions> configure, params string[] sheetNames)
        {
            if (configure == null) throw new ArgumentNullException(nameof(configure));
            var opt = new SheetViewOptions();
            configure(opt);
            return WithPreWriteAction(new SheetViewPreWriteAction(opt, sheetNames));
        }

        /// <summary>
        /// Configures Excel worksheet view properties for a specific worksheet by name.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithSheetView(string sheetName, Action<SheetViewOptions> configure)
        {
            if (string.IsNullOrWhiteSpace(sheetName)) throw new ArgumentException("Sheet name must not be empty.", nameof(sheetName));
            return WithSheetView(configure, sheetName);
        }

        /// <summary>
        /// Digitally signs the generated <c>.xlsx</c> output workbook using OOXML XML-DSig
        /// (<c>/_xmlsignatures/sig1.xml</c>) with <paramref name="certificate"/> (RSA-SHA256 / ECDSA-SHA256).
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithDigitalSignature(X509Certificate2 certificate)
        {
            if (certificate == null) throw new ArgumentNullException(nameof(certificate));
            _transformerFactory.SigningCertificate = certificate;
            return this;
        }

        /// <summary>
        /// Controls how VBA macros (<c>xl/vbaProject.bin</c>) inside <c>.xlsm</c> templates are handled:
        /// <see cref="MacroPolicy.Preserve"/>, <see cref="MacroPolicy.Strip"/>, or <see cref="MacroPolicy.Reject"/>.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithMacroPolicy(MacroPolicy policy)
        {
            _transformerFactory.MacroPolicy = policy;
            return this;
        }

        /// <summary>
        /// Locks workbook structure (preventing adding, deleting, renaming, hiding, or reordering worksheets)
        /// and/or workbook windows, with an optional workbook protection password.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithWorkbookProtection(
            string? password = null,
            bool lockStructure = true,
            bool lockWindows = false)
            => WithPreWriteAction(new WorkbookProtectionPreWriteAction(password, lockStructure, lockWindows));

        /// <summary>
        /// Injects a corporate color &amp; font theme (<c>xl/theme/theme1.xml</c>) into the generated <c>.xlsx</c> workbook.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithTheme(WorkbookThemeOptions theme)
        {
            if (theme == null) throw new ArgumentNullException(nameof(theme));
            _transformerFactory.ThemeOptions = theme;
            return this;
        }

        /// <summary>
        /// Configures and injects a custom OOXML color &amp; font theme into the generated <c>.xlsx</c> workbook.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithTheme(Action<WorkbookThemeOptions> configure)
        {
            if (configure == null) throw new ArgumentNullException(nameof(configure));
            var theme = new WorkbookThemeOptions();
            configure(theme);
            return WithTheme(theme);
        }

        /// <summary>
        /// Automatically generates a navigable Table of Contents worksheet at index 0 with clickable links
        /// to every visible worksheet and optional back-to-TOC navigation links.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithTableOfContents(Action<TocOptions>? configure = null)
        {
            var options = new TocOptions();
            configure?.Invoke(options);
            return WithPreWriteAction(new TableOfContentsPreWriteAction(options));
        }

        /// <summary>
        /// Scrubs document privacy metadata (Author, LastModifiedBy, Company, Manager, Custom XML, and optionally
        /// hidden sheets/rows/columns/comments) from the generated <c>.xlsx</c> workbook for GDPR compliance.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithPrivacyScrubber(Action<PrivacyScrubOptions>? configure = null)
        {
            var options = new PrivacyScrubOptions();
            configure?.Invoke(options);
            _transformerFactory.PrivacyScrubOptions = options;
            return this;
        }

        /// <summary>
        /// Applies a Microsoft Purview / Azure Information Protection (MSIP) Sensitivity Label
        /// to <c>docProps/custom.xml</c> on the generated <c>.xlsx</c> workbook.
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithSensitivityLabel(SensitivityLabelOptions label)
        {
            _transformerFactory.SensitivityLabel = label ?? throw new ArgumentNullException(nameof(label));
            return this;
        }

        /// <summary>
        /// Applies a Microsoft Purview / MSIP Sensitivity Label by name (e.g. <c>"Confidential"</c>, <c>"Internal"</c>).
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithSensitivityLabel(string labelName, string? labelId = null)
        {
            if (string.IsNullOrWhiteSpace(labelName)) throw new ArgumentException("Label name must not be empty.", nameof(labelName));
            var opt = new SensitivityLabelOptions { LabelName = labelName.Trim() };
            if (!string.IsNullOrWhiteSpace(labelId)) opt.LabelId = labelId!.Trim();
            _transformerFactory.SensitivityLabel = opt;
            return this;
        }

        /// <summary>
        /// Automatically optimizes the generated <c>.xlsx</c> workbook (trims phantom rows/cells, deduplicates shared strings,
        /// prunes unused styles, removes <c>calcChain.xml</c>, and recompresses ZIP entries).
        /// </summary>
        public JxlsNpoiTemplateFillerBuilder WithOptimization(Action<Jxls.Npoi.Optimization.WorkbookOptimizationOptions>? configure = null)
        {
            var options = new Jxls.Npoi.Optimization.WorkbookOptimizationOptions();
            configure?.Invoke(options);
            _transformerFactory.OptimizationOptions = options;
            return this;
        }
    }
}
