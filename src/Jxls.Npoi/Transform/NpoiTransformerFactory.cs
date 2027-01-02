using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Jxls.Builder;
using Jxls.Common;
using Jxls.Logging;
using Jxls.Npoi.Optimization;
using Jxls.Npoi.Security;
using Jxls.Util;
using NPOI.SS.UserModel;

namespace Jxls.Transform.Npoi
{
    public class NpoiTransformerFactory : IJxlsTransformerFactory
    {
        public string? TemplatePassword { get; set; }
        public string? OutputPassword { get; set; }
        public bool UseAgileEncryption { get; set; } = true;
        public MacroPolicy MacroPolicy { get; set; } = MacroPolicy.Preserve;
        public X509Certificate2? SigningCertificate { get; set; }
        public WorkbookThemeOptions? ThemeOptions { get; set; }
        public PrivacyScrubOptions? PrivacyScrubOptions { get; set; }
        public SensitivityLabelOptions? SensitivityLabel { get; set; }
        public WorkbookOptimizationOptions? OptimizationOptions { get; set; }
        public Jxls.Npoi.Template.ISubTemplateResolver? SubTemplateResolver { get; set; }

        public ITransformer Create(
            Stream template,
            Stream outputStream,
            JxlsStreaming streaming,
            IList<ITemplateProcessor> templatePreprocessors,
            IJxlsLogger logger)
        {
            Stream effectiveTemplate = WorkbookMacroHelper.ApplyMacroPolicy(template, MacroPolicy);
            IWorkbook workbook;
            try
            {
                workbook = OpenWorkbook(effectiveTemplate, TemplatePassword);
            }
            finally
            {
                if (!ReferenceEquals(effectiveTemplate, template))
                {
                    effectiveTemplate.Dispose();
                }
            }
            foreach (var tp in templatePreprocessors)
            {
                tp.Process(workbook, streaming, logger);
            }
            ITransformer transformer = CreateTransformer(workbook, streaming);
            transformer.Logger = logger;
            transformer.SetOutputStream(outputStream);
            if (transformer is NpoiTransformer npoiTransformer)
            {
                if (SubTemplateResolver != null)
                {
                    npoiTransformer.SubTemplateResolver = SubTemplateResolver;
                }
                if (!string.IsNullOrEmpty(OutputPassword))
                {
                    npoiTransformer.OutputPassword = OutputPassword;
                    npoiTransformer.UseAgileEncryption = UseAgileEncryption;
                }
                if (SigningCertificate != null)
                {
                    npoiTransformer.SigningCertificate = SigningCertificate;
                }
                if (ThemeOptions != null)
                {
                    npoiTransformer.ThemeOptions = ThemeOptions;
                }
                if (PrivacyScrubOptions != null)
                {
                    npoiTransformer.PrivacyScrubOptions = PrivacyScrubOptions;
                }
                if (SensitivityLabel != null)
                {
                    npoiTransformer.SensitivityLabel = SensitivityLabel;
                }
                if (OptimizationOptions != null)
                {
                    npoiTransformer.OptimizationOptions = OptimizationOptions;
                }
            }
            return transformer;
        }

        public static IWorkbook OpenWorkbook(Stream template, string? password = null)
        {
            try
            {
                return WorkbookEncryptionHelper.OpenWorkbook(template, password);
            }
            catch (JxlsException)
            {
                throw;
            }
            catch (Exception e)
            {
                throw new CannotOpenWorkbookException(e);
            }
        }

        protected virtual ITransformer CreateTransformer(IWorkbook workbook, JxlsStreaming streaming)
        {
            if (streaming.IsAutoDetect)
            {
                return new SelectSheetsForStreamingNpoiTransformer(
                    workbook,
                    GetAllSheetsInWhichStreamingIsConfigured(workbook),
                    streaming.RowAccessWindowSize,
                    streaming.CompressTmpFiles,
                    streaming.UseSharedStringsTable);
            }
            if (streaming.SheetNames != null)
            {
                return new SelectSheetsForStreamingNpoiTransformer(
                    workbook,
                    streaming.SheetNames,
                    streaming.RowAccessWindowSize,
                    streaming.CompressTmpFiles,
                    streaming.UseSharedStringsTable);
            }
            if (streaming.IsStreaming)
            {
                return new SelectSheetsForStreamingNpoiTransformer(
                    workbook,
                    true,
                    streaming.RowAccessWindowSize,
                    streaming.CompressTmpFiles,
                    streaming.UseSharedStringsTable);
            }
            return new NpoiTransformer(workbook, false);
        }

        public static ISet<string> GetAllSheetsInWhichStreamingIsConfigured(IWorkbook workbook)
        {
            var sheetNames = new HashSet<string>(StringComparer.Ordinal);
            for (int i = 0; i < workbook.NumberOfSheets; i++)
            {
                ISheet sheet = workbook.GetSheetAt(i);
                if (IsStreamingEnabled(sheet))
                {
                    sheetNames.Add(sheet.SheetName);
                }
            }
            return sheetNames;
        }

        public static bool IsStreamingEnabled(ISheet sheet)
        {
            foreach (IComment comment in sheet.GetCellComments().Values)
            {
                string? text = comment.String?.String;
                if (text != null && text.Contains("sheetStreaming=\"true\""))
                {
                    return true;
                }
            }
            return false;
        }
    }
}
