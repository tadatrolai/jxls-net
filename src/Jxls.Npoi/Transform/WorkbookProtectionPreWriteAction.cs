using System;
using System.Text;
using Jxls.Common;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that locks workbook structure (preventing adding, deleting, renaming, hiding, or
    /// reordering sheets) and/or workbook windows, with an optional Excel workbook protection password.
    /// </summary>
    public sealed class WorkbookProtectionPreWriteAction : IPreWriteAction
    {
        private readonly string? _password;
        private readonly bool _lockStructure;
        private readonly bool _lockWindows;

        public WorkbookProtectionPreWriteAction(string? password = null, bool lockStructure = true, bool lockWindows = false)
        {
            _password = password;
            _lockStructure = lockStructure;
            _lockWindows = lockWindows;
        }

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer)
            {
                return;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            if (targetWb is not XSSFWorkbook xssfWorkbook)
            {
                return;
            }

            if (_lockStructure)
            {
                xssfWorkbook.LockStructure();
            }

            if (_lockWindows)
            {
                xssfWorkbook.LockWindows();
            }

            if (!string.IsNullOrEmpty(_password))
            {
                var ctWb = xssfWorkbook.GetCTWorkbook();
                ctWb.workbookProtection ??= new CT_WorkbookProtection();
                ctWb.workbookProtection.lockStructure = _lockStructure;
                ctWb.workbookProtection.lockWindows = _lockWindows;
                ushort hash = ComputeExcelXorPasswordHash(_password!);
                ctWb.workbookProtection.workbookPassword = new[] { (byte)(hash >> 8), (byte)(hash & 0xFF) };
            }
        }

        /// <summary>
        /// Standard MS-OFFCRYPTO / ECMA-376 legacy Excel 16-bit XOR password hash used in
        /// <c>&lt;workbookProtection workbookPassword="XXXX"/&gt;</c>.
        /// </summary>
        internal static ushort ComputeExcelXorPasswordHash(string password)
        {
            byte[] bytes = Encoding.UTF8.GetBytes(password);
            int hash = 0;
            for (int i = bytes.Length - 1; i >= 0; i--)
            {
                hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7FFF);
                hash ^= bytes[i];
            }
            hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7FFF);
            hash ^= bytes.Length;
            hash ^= 0xCE4B;
            return (ushort)(hash & 0xFFFF);
        }
    }
}
