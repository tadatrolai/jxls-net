using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security;
using System.Text;
using Jxls.Command.Npoi;
using Jxls.Common;
using NPOI.OpenXml4Net.OPC;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that materializes <c>jx:formControl</c> definitions into native OOXML
    /// <c>/xl/ctrlProps/ctrlPropN.xml</c> parts linked from the worksheet relationships, plus
    /// matching Excel <see cref="IDataValidation"/> list constraints for dropdown controls.
    /// Automatically registered by <see cref="JxlsNpoiTemplateFillerBuilder"/>.
    /// </summary>
    public sealed class FormControlPreWriteAction : IPreWriteAction
    {
        private const string CtrlPropContentType = "application/vnd.ms-excel.controlproperties+xml";
        private const string CtrlPropRelType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp";
        private static readonly Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer)
            {
                return;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            if (!FormControlCommand.WorkbookFormControls.TryGetValue(targetWb, out var controls) || controls.Count == 0)
            {
                return;
            }

            List<FormControlDefinition> snapshot;
            lock (controls)
            {
                snapshot = controls.ToList();
                controls.Clear();
            }

            int ctrlIndex = 1;
            foreach (var def in snapshot)
            {
                var sheet = targetWb.GetSheet(def.SheetName);
                if (sheet == null) continue;

                // 1. For dropdown controls, also apply native Excel DataValidation list so desktop Excel & PDF AcroForm work seamlessly
                if (def.ControlType == "dropdown")
                {
                    ApplyDropdownValidation(sheet, def);
                }

                // 2. For .xlsx workbooks, emit OOXML /xl/ctrlProps/ctrlPropN.xml part + worksheet relationship
                if (sheet is XSSFSheet xssfSheet)
                {
                    var pkg = xssfSheet.GetPackagePart()?.Package;
                    var sheetPart = xssfSheet.GetPackagePart();
                    if (pkg != null && sheetPart != null)
                    {
                        string partUri = $"/xl/ctrlProps/ctrlProp{ctrlIndex++}.xml";
                        var partName = PackagingUriHelper.CreatePartName(partUri);
                        while (pkg.ContainPart(partName))
                        {
                            partUri = $"/xl/ctrlProps/ctrlProp{ctrlIndex++}.xml";
                            partName = PackagingUriHelper.CreatePartName(partUri);
                        }

                        var part = pkg.CreatePart(partName, CtrlPropContentType);
                        string xml = BuildCtrlPropXml(def);
                        using (var stream = part.GetOutputStream())
                        {
                            byte[] bytes = Utf8NoBom.GetBytes(xml);
                            stream.Write(bytes, 0, bytes.Length);
                        }

                        sheetPart.AddRelationship(partName, TargetMode.Internal, CtrlPropRelType);
                    }
                }
            }
        }

        private static void ApplyDropdownValidation(ISheet sheet, FormControlDefinition def)
        {
            var helper = sheet.GetDataValidationHelper();
            if (helper == null) return;

            IDataValidationConstraint? constraint = null;
            if (!string.IsNullOrWhiteSpace(def.Options))
            {
                string[] items = def.Options!
                    .Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(s => s.Trim())
                    .Where(s => s.Length > 0)
                    .ToArray();
                if (items.Length > 0)
                {
                    constraint = helper.CreateExplicitListConstraint(items);
                }
            }
            else if (!string.IsNullOrWhiteSpace(def.ListRange))
            {
                constraint = helper.CreateFormulaListConstraint(def.ListRange!);
            }

            if (constraint == null) return;

            var region = new CellRangeAddressList(def.Row, def.Row, def.Col, def.Col);
            var validation = helper.CreateValidation(constraint, region);
            validation.ShowErrorBox = true;
            sheet.AddValidationData(validation);
        }

        private static string BuildCtrlPropXml(FormControlDefinition def)
        {
            string objType = def.ControlType switch
            {
                "dropdown" => "Drop",
                "checkbox" => "CheckBox",
                "radio" => "Radio",
                "spin" => "Spin",
                "scroll" => "Scroll",
                "button" => "Button",
                _ => "Edit"
            };

            string linkCell = !string.IsNullOrWhiteSpace(def.LinkedCell)
                ? def.LinkedCell!
                : new CellReference(def.Row, def.Col).FormatAsString();

            var sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<formControlPr xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"");
            sb.Append(" objectType=\"").Append(objType).Append('"');
            sb.Append(" fmlaLink=\"").Append(SecurityElement.Escape(linkCell)).Append('"');

            if (!string.IsNullOrWhiteSpace(def.Name))
            {
                sb.Append(" name=\"").Append(SecurityElement.Escape(def.Name!)).Append('"');
            }
            if (!string.IsNullOrWhiteSpace(def.ListRange))
            {
                sb.Append(" fmlaRange=\"").Append(SecurityElement.Escape(def.ListRange!)).Append('"');
            }
            if (def.ControlType == "checkbox" || def.ControlType == "radio")
            {
                bool isChecked = string.Equals(def.Value, "true", StringComparison.OrdinalIgnoreCase) ||
                                 def.Value == "1" ||
                                 string.Equals(def.Value, "yes", StringComparison.OrdinalIgnoreCase);
                sb.Append(" checked=\"").Append(isChecked ? "Checked" : "Unchecked").Append('"');
            }
            if (def.ControlType == "spin" || def.ControlType == "scroll")
            {
                sb.Append(" min=\"").Append(def.Min.ToString(CultureInfo.InvariantCulture)).Append('"');
                sb.Append(" max=\"").Append(def.Max.ToString(CultureInfo.InvariantCulture)).Append('"');
                sb.Append(" inc=\"").Append(Math.Max(1, def.Step).ToString(CultureInfo.InvariantCulture)).Append('"');
            }
            sb.Append(" />");
            return sb.ToString();
        }
    }
}
