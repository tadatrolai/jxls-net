using System;
using System.Collections.Generic;
using System.IO;
using Jxls.Builder;
using Jxls.Logging;
using Jxls.Util;
using NPOI.SS.UserModel;

namespace Jxls.Transform.Npoi
{
    public class NpoiTransformerFactory : IJxlsTransformerFactory
    {
        public ITransformer Create(
            Stream template,
            Stream outputStream,
            JxlsStreaming streaming,
            IList<ITemplateProcessor> templatePreprocessors,
            IJxlsLogger logger)
        {
            IWorkbook workbook = OpenWorkbook(template);
            foreach (var tp in templatePreprocessors)
            {
                tp.Process(workbook, streaming, logger);
            }
            ITransformer transformer = CreateTransformer(workbook, streaming);
            transformer.Logger = logger;
            transformer.SetOutputStream(outputStream);
            return transformer;
        }

        public static IWorkbook OpenWorkbook(Stream template)
        {
            try
            {
                return WorkbookFactory.Create(template);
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
