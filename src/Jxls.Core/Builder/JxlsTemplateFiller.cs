using System;
using System.Collections.Generic;
using System.IO;
using Jxls.Area;
using Jxls.Command;
using Jxls.Common;
using Jxls.Transform;

namespace Jxls.Builder
{
    public class JxlsTemplateFiller
    {
        protected readonly JxlsOptions Options;
        protected readonly Stream Template;
        protected ITransformer? Transformer;
        protected List<IArea>? Areas;
        private IContext? _context;

        public JxlsTemplateFiller(JxlsOptions options, Stream template)
        {
            Options = options ?? throw new ArgumentNullException(nameof(options));
            Template = template ?? throw new ArgumentNullException(nameof(template));
        }

        public virtual void Fill(IDictionary<string, object?> data, IJxlsOutput output)
        {
            if (data == null) throw new ArgumentNullException(nameof(data));
            if (output == null) throw new ArgumentNullException(nameof(output));

            try
            {
                using var outputStream = output.GetOutputStream();
                CreateTransformer(outputStream);
                ConfigureTransformer();
                InstallCommands();
                ProcessAreas(data);
                PreWrite();
                Write();
            }
            catch (IOException e)
            {
                throw new JxlsTemplateFillException(e);
            }
            finally
            {
                if (Transformer is IDisposable d)
                {
                    d.Dispose();
                }
                _context = null;
                Areas = null;
                Transformer = null;
            }
        }

        protected virtual void CreateTransformer(Stream outputStream)
        {
            Transformer = Options.TransformerFactory.Create(
                Template,
                outputStream,
                Options.Streaming,
                Options.TemplatePreprocessors,
                Options.Logger);
        }

        protected virtual void ConfigureTransformer()
        {
            Transformer!.SetIgnoreColumnProps(Options.IgnoreColumnProps);
            Transformer.SetIgnoreRowProps(Options.IgnoreRowProps);
            if (Options.SheetCreator != null)
            {
                Transformer.SetSheetCreator(Options.SheetCreator);
            }
        }

        private void InstallCommands()
        {
            if (Options.AreaBuilder is ICommandMappings cm)
            {
                foreach (var kvp in Options.Commands)
                {
                    cm.AddCommandMapping(kvp.Key, kvp.Value);
                }
            }
        }

        protected virtual void ProcessAreas(IDictionary<string, object?> data)
        {
            Areas = Options.AreaBuilder.Build(Transformer!, Options.ClearTemplateCells);
            _context = CreateContext(CreateExpressionEvaluatorContext(), data, Options.RunVarAccess);
            _context.IsUpdateCellDataArea = Options.UpdateCellDataArea;
            foreach (var ee in Options.NeedsPublicContextList)
            {
                ee.SetPublicContext(_context);
            }

            foreach (var area in Areas)
            {
                area.ApplyAt(new CellRef(area.StartCellRef.CellName), _context);
            }

            if (Options.FormulaProcessor != null)
            {
                foreach (var area in Areas)
                {
                    area.ProcessFormulas(Options.FormulaProcessor);
                }
            }
        }

        protected virtual IContext CreateContext(
            ExpressionEvaluatorContext expressionEvaluatorContext,
            IDictionary<string, object?> data,
            IRunVarAccess? runVarAccess)
            => new ContextImpl(expressionEvaluatorContext, data, runVarAccess);

        protected virtual ExpressionEvaluatorContext CreateExpressionEvaluatorContext()
            => new(Options.ExpressionEvaluatorFactory, Options.ExpressionNotationBegin, Options.ExpressionNotationEnd);

        protected virtual void PreWrite()
        {
            Transformer!.IsEvaluateFormulas = Options.RecalculateFormulasBeforeSaving;
            Transformer.IsFullFormulaRecalculationOnOpening = Options.RecalculateFormulasOnOpening;

            Action<string>? action = Options.KeepTemplateSheet switch
            {
                KeepTemplateSheet.Delete => sheetName => Transformer.DeleteSheet(sheetName),
                KeepTemplateSheet.Hide => sheetName => Transformer.SetHidden(sheetName, true),
                _ => null
            };

            if (action != null && Areas != null)
            {
                foreach (var sheetName in GetSheetsNameOfMultiSheetTemplate(Areas))
                {
                    action(sheetName);
                }
            }

            if (_context != null)
            {
                foreach (var preWriteAction in Options.PreWriteActions)
                {
                    preWriteAction.PreWrite(Transformer, _context);
                }
            }
        }

        public static List<string> GetSheetsNameOfMultiSheetTemplate(IList<IArea> areaList)
        {
            var templateSheetsName = new List<string>();
            foreach (var xlsArea in areaList)
            {
                foreach (var command in xlsArea.FindCommandByName(EachCommand.CommandName))
                {
                    if (command is EachCommand each && !string.IsNullOrEmpty(each.Multisheet))
                    {
                        if (!string.IsNullOrEmpty(xlsArea.AreaRef.SheetName))
                        {
                            templateSheetsName.Add(xlsArea.AreaRef.SheetName!);
                        }
                        break;
                    }
                }
            }
            return templateSheetsName;
        }

        protected virtual void Write() => Transformer!.Write();
    }
}
