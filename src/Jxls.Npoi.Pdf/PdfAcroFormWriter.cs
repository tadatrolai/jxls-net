using System;
using System.Collections.Generic;
using System.Text;

namespace Jxls.Npoi.Pdf.Internal
{
    internal enum PdfAcroFieldType
    {
        Text,
        CheckBox,
        ComboBox,
        PushButton
    }

    internal sealed class PdfFormWidgetAnnotation
    {
        public PdfAcroFieldType FieldType { get; set; } = PdfAcroFieldType.Text;
        public string Name { get; set; } = "Field";
        public float X { get; set; }
        public float YTop { get; set; }
        public float Width { get; set; }
        public float Height { get; set; }
        public string? Value { get; set; }
        public bool IsChecked { get; set; }
        public List<string> Options { get; } = new();
    }

    /// <summary>
    /// Serializes interactive PDF AcroForm widget annotations (<c>/Subtype /Widget</c>) for
    /// Text (<c>/FT /Tx</c>), CheckBox/Button (<c>/FT /Btn</c>), and ComboBox (<c>/FT /Ch</c>) fields.
    /// </summary>
    internal static class PdfAcroFormWriter
    {
        public static string BuildWidgetDictionary(
            int objId,
            int pageObjId,
            float pageHeightPt,
            PdfFormWidgetAnnotation widget,
            Func<int, string, string> encodeMeta,
            Func<int, string, string> encodeAscii)
        {
            float y1 = pageHeightPt - widget.YTop - widget.Height;
            float y2 = pageHeightPt - widget.YTop;
            string rect = $"[ {PdfDocumentWriter.Fmt(widget.X)} {PdfDocumentWriter.Fmt(y1)} {PdfDocumentWriter.Fmt(widget.X + widget.Width)} {PdfDocumentWriter.Fmt(y2)} ]";
            string fieldName = encodeMeta(objId, widget.Name);
            string da = encodeAscii(objId, "/F1 9 Tf 0 g");

            switch (widget.FieldType)
            {
                case PdfAcroFieldType.CheckBox:
                {
                    string state = widget.IsChecked ? "/Yes" : "/Off";
                    return $"<< /Type /Annot /Subtype /Widget /FT /Btn /P {pageObjId} 0 R /Rect {rect} /F 4 " +
                           $"/T {fieldName} /V {state} /AS {state} /DA {da} " +
                           $"/MK << /BC [ 0.35 0.35 0.35 ] /BG [ 1 1 1 ] /CA (4) >> >>";
                }

                case PdfAcroFieldType.ComboBox:
                {
                    var optSb = new StringBuilder("[ ");
                    foreach (var opt in widget.Options)
                    {
                        optSb.Append(encodeMeta(objId, opt)).Append(' ');
                    }
                    optSb.Append(']');
                    string valPart = !string.IsNullOrEmpty(widget.Value)
                        ? $" /V {encodeMeta(objId, widget.Value!)} /DV {encodeMeta(objId, widget.Value!)}"
                        : string.Empty;
                    // /Ff 131072 = Combo flag (bit 18)
                    return $"<< /Type /Annot /Subtype /Widget /FT /Ch /Ff 131072 /P {pageObjId} 0 R /Rect {rect} /F 4 " +
                           $"/T {fieldName}{valPart} /Opt {optSb} /DA {da} " +
                           $"/MK << /BC [ 0.45 0.45 0.5 ] /BG [ 0.98 0.98 1 ] >> >>";
                }

                case PdfAcroFieldType.PushButton:
                {
                    string caption = encodeMeta(objId, string.IsNullOrWhiteSpace(widget.Value) ? widget.Name : widget.Value!);
                    // /Ff 65536 = Pushbutton flag (bit 17)
                    return $"<< /Type /Annot /Subtype /Widget /FT /Btn /Ff 65536 /P {pageObjId} 0 R /Rect {rect} /F 4 " +
                           $"/T {fieldName} /DA {da} /MK << /BC [ 0.25 0.35 0.55 ] /BG [ 0.9 0.93 0.98 ] /CA {caption} >> >>";
                }

                case PdfAcroFieldType.Text:
                default:
                {
                    string valPart = !string.IsNullOrEmpty(widget.Value)
                        ? $" /V {encodeMeta(objId, widget.Value!)} /DV {encodeMeta(objId, widget.Value!)}"
                        : string.Empty;
                    return $"<< /Type /Annot /Subtype /Widget /FT /Tx /P {pageObjId} 0 R /Rect {rect} /F 4 " +
                           $"/T {fieldName}{valPart} /DA {da} " +
                           $"/MK << /BC [ 0.5 0.5 0.5 ] /BG [ 0.98 0.99 1 ] >> >>";
                }
            }
        }
    }
}
