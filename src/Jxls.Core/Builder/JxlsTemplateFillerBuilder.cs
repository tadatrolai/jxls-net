using System;
using System.Collections.Generic;
using System.IO;
using Jxls.Builder.Xls;
using Jxls.Common;
using Jxls.Expression;
using Jxls.Formula;
using Jxls.Logging;
using Jxls.Transform;
using Jxls.Util;

namespace Jxls.Builder
{
    public class JxlsTemplateFillerBuilder<TSelf> where TSelf : JxlsTemplateFillerBuilder<TSelf>
    {
        public const string DefaultExpressionBegin = "${";
        public const string DefaultExpressionEnd = "}";

        private IExpressionEvaluatorFactory _expressionEvaluatorFactory = new DynamicExpressoEvaluatorFactory();
        protected string ExpressionNotationBegin = DefaultExpressionBegin;
        protected string ExpressionNotationEnd = DefaultExpressionEnd;
        protected IJxlsLogger Logger = new ConsoleJxlsLogger();
        private IFormulaProcessor? _formulaProcessor = new StandardFormulaProcessor();
        protected bool UpdateCellDataArea = true;
        protected bool IgnoreColumnProps = false;
        protected bool IgnoreRowProps = false;
        protected bool RecalculateFormulasBeforeSaving = true;
        protected bool RecalculateFormulasOnOpening = false;
        protected KeepTemplateSheet KeepTemplateSheet = KeepTemplateSheet.Delete;
        private IAreaBuilder _areaBuilder = new XlsCommentAreaBuilder();
        protected readonly Dictionary<string, Type> Commands = new(StringComparer.Ordinal);
        protected bool ClearTemplateCells = true;
        private IJxlsTransformerFactory? _transformerFactory;
        private JxlsStreaming _streaming = JxlsStreaming.StreamingOff;
        protected Stream? Template;
        protected readonly List<INeedsPublicContext> NeedsContextList = new();
        protected readonly List<IPreWriteAction> PreWriteActions = new();
        protected IRunVarAccess? RunVarAccess;
        private ISheetCreator? _sheetCreator;
        protected readonly List<ITemplateProcessor> TemplatePreprocessors = new();

        public virtual JxlsTemplateFiller Build()
        {
            if (Logger == null)
            {
                throw new JxlsException("Please call WithLogger()");
            }
            if (_transformerFactory == null)
            {
                throw new JxlsException("Please call WithTransformerFactory()");
            }
            if (Template == null)
            {
                throw new JxlsException("Please call WithTemplate()");
            }
            return new JxlsTemplateFiller(GetOptions(), Template);
        }

        public void BuildAndFill(IDictionary<string, object?> data, IJxlsOutput output)
            => Build().Fill(data, output);

        public void BuildAndFill(IDictionary<string, object?> data, string outputFilePath)
            => BuildAndFill(data, new JxlsOutputFile(outputFilePath));

        public void BuildAndFill(IDictionary<string, object?> data, FileInfo outputFile)
            => BuildAndFill(data, new JxlsOutputFile(outputFile));

        public byte[] BuildAndFill(IDictionary<string, object?> data)
        {
            using var ms = new MemoryStream();
            BuildAndFill(data, new JxlsOutputStream(ms));
            return ms.ToArray();
        }

        public JxlsOptions GetOptions()
            => new(
                _expressionEvaluatorFactory,
                ExpressionNotationBegin,
                ExpressionNotationEnd,
                Logger,
                _formulaProcessor,
                UpdateCellDataArea,
                IgnoreColumnProps,
                IgnoreRowProps,
                RecalculateFormulasBeforeSaving,
                RecalculateFormulasOnOpening,
                KeepTemplateSheet,
                _areaBuilder,
                Commands,
                ClearTemplateCells,
                _transformerFactory!,
                _streaming,
                NeedsContextList,
                PreWriteActions,
                RunVarAccess,
                _sheetCreator,
                TemplatePreprocessors);

        public TSelf WithExpressionEvaluatorFactory(IExpressionEvaluatorFactory expressionEvaluatorFactory)
        {
            _expressionEvaluatorFactory = expressionEvaluatorFactory ?? throw new ArgumentNullException(nameof(expressionEvaluatorFactory));
            return (TSelf)this;
        }

        public IExpressionEvaluatorFactory GetExpressionEvaluatorFactory() => _expressionEvaluatorFactory;

        public TSelf WithExpressionNotation(string? begin, string? end)
        {
            ExpressionNotationBegin = begin ?? DefaultExpressionBegin;
            ExpressionNotationEnd = end ?? DefaultExpressionEnd;
            return (TSelf)this;
        }

        public TSelf WithLogger(IJxlsLogger logger)
        {
            Logger = logger ?? throw new ArgumentNullException(nameof(logger));
            return (TSelf)this;
        }

        public TSelf WithFormulaProcessor(IFormulaProcessor? formulaProcessor)
        {
            _formulaProcessor = formulaProcessor;
            return (TSelf)this;
        }

        public IFormulaProcessor? GetFormulaProcessor() => _formulaProcessor;

        public TSelf WithFastFormulaProcessor()
            => WithFormulaProcessor(new FastFormulaProcessor());

        public TSelf WithUpdateCellDataArea(bool updateCellDataArea)
        {
            UpdateCellDataArea = updateCellDataArea;
            return (TSelf)this;
        }

        public TSelf WithIgnoreColumnProps(bool ignoreColumnProps)
        {
            IgnoreColumnProps = ignoreColumnProps;
            return (TSelf)this;
        }

        public TSelf WithIgnoreRowProps(bool ignoreRowProps)
        {
            IgnoreRowProps = ignoreRowProps;
            return (TSelf)this;
        }

        public TSelf WithRecalculateFormulasBeforeSaving(bool recalculateFormulasBeforeSaving)
        {
            RecalculateFormulasBeforeSaving = recalculateFormulasBeforeSaving;
            return (TSelf)this;
        }

        public TSelf WithRecalculateFormulasOnOpening(bool recalculateFormulasOnOpening)
        {
            RecalculateFormulasOnOpening = recalculateFormulasOnOpening;
            return (TSelf)this;
        }

        public TSelf WithKeepTemplateSheet(KeepTemplateSheet keepTemplateSheet)
        {
            KeepTemplateSheet = keepTemplateSheet;
            return (TSelf)this;
        }

        public TSelf WithAreaBuilder(IAreaBuilder areaBuilder)
        {
            _areaBuilder = areaBuilder ?? throw new ArgumentNullException(nameof(areaBuilder));
            return (TSelf)this;
        }

        public IAreaBuilder GetAreaBuilder() => _areaBuilder;

        public TSelf WithCommand(string name, Type commandClass)
        {
            Commands[name] = commandClass;
            return (TSelf)this;
        }

        public TSelf WithClearTemplateCells(bool clearTemplateCells)
        {
            ClearTemplateCells = clearTemplateCells;
            return (TSelf)this;
        }

        public TSelf WithTransformerFactory(IJxlsTransformerFactory transformerFactory)
        {
            _transformerFactory = transformerFactory ?? throw new ArgumentNullException(nameof(transformerFactory));
            return (TSelf)this;
        }

        public IJxlsTransformerFactory? GetTransformerFactory() => _transformerFactory;

        public TSelf WithStreaming(JxlsStreaming? streaming)
        {
            _streaming = streaming ?? JxlsStreaming.StreamingOff;
            return (TSelf)this;
        }

        public JxlsStreaming GetStreaming() => _streaming;

        public TSelf NeedsPublicContext(INeedsPublicContext needsPublicContext)
        {
            if (needsPublicContext == null) throw new ArgumentNullException(nameof(needsPublicContext));
            NeedsContextList.Add(needsPublicContext);
            return (TSelf)this;
        }

        public TSelf WithTemplatePreprocessor(ITemplateProcessor templatePreprocessor)
        {
            if (templatePreprocessor == null) throw new ArgumentNullException(nameof(templatePreprocessor));
            TemplatePreprocessors.Add(templatePreprocessor);
            return (TSelf)this;
        }

        public TSelf WithPreWriteAction(IPreWriteAction preWriteAction)
        {
            if (preWriteAction == null) throw new ArgumentNullException(nameof(preWriteAction));
            PreWriteActions.Add(preWriteAction);
            return (TSelf)this;
        }

        public TSelf WithRunVarAccess(IRunVarAccess runVarAccess)
        {
            RunVarAccess = runVarAccess;
            return (TSelf)this;
        }

        public TSelf WithSheetCreator(ISheetCreator sheetCreator)
        {
            _sheetCreator = sheetCreator;
            return (TSelf)this;
        }

        public ISheetCreator? GetSheetCreator() => _sheetCreator;

        public TSelf WithTemplate(Stream templateInputStream)
        {
            Template = templateInputStream ?? throw new CannotOpenWorkbookException();
            return (TSelf)this;
        }

        public TSelf WithTemplate(FileInfo templateFile)
        {
            if (templateFile == null) throw new ArgumentNullException(nameof(templateFile));
            if (!templateFile.Exists)
            {
                throw new JxlsException($"Template file does not exist: {templateFile.FullName}");
            }
            return WithTemplate(File.OpenRead(templateFile.FullName));
        }

        public TSelf WithTemplate(string templateFileName)
        {
            if (string.IsNullOrWhiteSpace(templateFileName))
            {
                throw new ArgumentException("Please specify templateFileName", nameof(templateFileName));
            }
            return WithTemplate(new FileInfo(templateFileName));
        }
    }

    public class JxlsTemplateFillerBuilder : JxlsTemplateFillerBuilder<JxlsTemplateFillerBuilder>
    {
        public static JxlsTemplateFillerBuilder NewInstance() => new();
    }
}
