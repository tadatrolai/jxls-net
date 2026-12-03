using System;
using System.Collections.Generic;
using Jxls.Common;
using Jxls.Expression;
using Jxls.Formula;
using Jxls.Logging;
using Jxls.Transform;

namespace Jxls.Builder
{
    public class JxlsOptions
    {
        public IExpressionEvaluatorFactory ExpressionEvaluatorFactory { get; }
        public string ExpressionNotationBegin { get; }
        public string ExpressionNotationEnd { get; }
        public IJxlsLogger Logger { get; }
        public IFormulaProcessor? FormulaProcessor { get; }
        public bool UpdateCellDataArea { get; }
        public bool IgnoreColumnProps { get; }
        public bool IgnoreRowProps { get; }
        public bool RecalculateFormulasBeforeSaving { get; }
        public bool RecalculateFormulasOnOpening { get; }
        public KeepTemplateSheet KeepTemplateSheet { get; }
        public IAreaBuilder AreaBuilder { get; }
        public IDictionary<string, Type> Commands { get; }
        public bool ClearTemplateCells { get; }
        public IJxlsTransformerFactory TransformerFactory { get; }
        public JxlsStreaming Streaming { get; }
        public IList<INeedsPublicContext> NeedsPublicContextList { get; }
        public IList<IPreWriteAction> PreWriteActions { get; }
        public IRunVarAccess? RunVarAccess { get; }
        public ISheetCreator? SheetCreator { get; }
        public IList<ITemplateProcessor> TemplatePreprocessors { get; }

        public JxlsOptions(
            IExpressionEvaluatorFactory expressionEvaluatorFactory,
            string expressionNotationBegin,
            string expressionNotationEnd,
            IJxlsLogger logger,
            IFormulaProcessor? formulaProcessor,
            bool updateCellDataArea,
            bool ignoreColumnProps,
            bool ignoreRowProps,
            bool recalculateFormulasBeforeSaving,
            bool recalculateFormulasOnOpening,
            KeepTemplateSheet keepTemplateSheet,
            IAreaBuilder areaBuilder,
            IDictionary<string, Type> commands,
            bool clearTemplateCells,
            IJxlsTransformerFactory transformerFactory,
            JxlsStreaming streaming,
            IList<INeedsPublicContext> needsPublicContextList,
            IList<IPreWriteAction> preWriteActions,
            IRunVarAccess? runVarAccess,
            ISheetCreator? sheetCreator,
            IList<ITemplateProcessor> templatePreprocessors)
        {
            ExpressionEvaluatorFactory = expressionEvaluatorFactory;
            ExpressionNotationBegin = expressionNotationBegin;
            ExpressionNotationEnd = expressionNotationEnd;
            Logger = logger;
            FormulaProcessor = formulaProcessor;
            UpdateCellDataArea = updateCellDataArea;
            IgnoreColumnProps = ignoreColumnProps;
            IgnoreRowProps = ignoreRowProps;
            RecalculateFormulasBeforeSaving = recalculateFormulasBeforeSaving;
            RecalculateFormulasOnOpening = recalculateFormulasOnOpening;
            KeepTemplateSheet = keepTemplateSheet;
            AreaBuilder = areaBuilder;
            Commands = commands;
            ClearTemplateCells = clearTemplateCells;
            TransformerFactory = transformerFactory;
            Streaming = streaming;
            NeedsPublicContextList = needsPublicContextList;
            PreWriteActions = preWriteActions;
            RunVarAccess = runVarAccess;
            SheetCreator = sheetCreator;
            TemplatePreprocessors = templatePreprocessors;
        }
    }
}
