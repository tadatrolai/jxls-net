using System;
using System.Collections.Generic;
using System.IO;
using Jxls.Common;
using Jxls.Npoi.Barcodes;
using Jxls.Npoi.Calculation;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public sealed class V71LambdaFinancialBarcodeTests
    {
        [Fact]
        public void Tc04_Lambda_Functional_Regex_And_FinancialFunctions_EvaluateAccurately()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Calc");

            // Data A1:A3 = 10, 20, 30; B1:B3 = 2, 3, 4
            for (int i = 0; i < 3; i++)
            {
                var row = sheet.CreateRow(i);
                row.CreateCell(0).SetCellValue((i + 1) * 10.0);
                row.CreateCell(1).SetCellValue(i + 2.0);
            }

            // Immediate LAMBDA invocation
            var cLambda = sheet.CreateRow(4).CreateCell(0);
            DynamicArrayEvaluator.SetDynamicArrayFormula(cLambda, "LAMBDA(x, y, x * y + 5)(6, 7)");

            // MAP over A1:A3
            var cMap = sheet.CreateRow(5).CreateCell(0);
            DynamicArrayEvaluator.SetDynamicArrayFormula(cMap, "MAP(A1:A3, LAMBDA(v, v * 2))");

            // REDUCE sum of A1:A3
            var cReduce = sheet.CreateRow(9).CreateCell(0);
            DynamicArrayEvaluator.SetDynamicArrayFormula(cReduce, "REDUCE(0, A1:A3, LAMBDA(acc, v, acc + v))");

            // SCAN running total of A1:A3
            var cScan = sheet.CreateRow(10).CreateCell(0);
            DynamicArrayEvaluator.SetDynamicArrayFormula(cScan, "SCAN(0, A1:A3, LAMBDA(acc, v, acc + v))");

            // BYROW sum of A1:B3
            var cByRow = sheet.CreateRow(14).CreateCell(0);
            DynamicArrayEvaluator.SetDynamicArrayFormula(cByRow, "BYROW(A1:B3, LAMBDA(r, SUM(r)))");

            // MAKEARRAY 2x2 multiplication table
            var cMake = sheet.CreateRow(18).CreateCell(0);
            DynamicArrayEvaluator.SetDynamicArrayFormula(cMake, "MAKEARRAY(2, 2, LAMBDA(r, c, r * c))");

            // Recursion depth guard -> #CALC!
            var cRec = sheet.CreateRow(21).CreateCell(0);
            DynamicArrayEvaluator.SetDynamicArrayFormula(cRec, "LET(inf, LAMBDA(n, inf(n + 1)), inf(1))");

            // Financial & Regex formulas on sheet 2
            var fin = wb.CreateSheet("Fin");
            // Cash flows for XIRR / XNPV / IRR
            double[] cf = { -10000, 2750, 4250, 3250, 2750 };
            DateTime[] dt =
            {
                new DateTime(2025, 1, 1),
                new DateTime(2025, 3, 1),
                new DateTime(2025, 10, 30),
                new DateTime(2026, 2, 15),
                new DateTime(2026, 4, 1)
            };
            for (int i = 0; i < cf.Length; i++)
            {
                var r = fin.CreateRow(i);
                r.CreateCell(0).SetCellValue(cf[i]);
                r.CreateCell(1).SetCellValue(DateUtil.GetExcelDate(dt[i]));
            }

            var fRow = fin.CreateRow(6);
            var cXnpv = fRow.CreateCell(0); cXnpv.SetCellFormula("XNPV(0.09, A1:A5, B1:B5)");
            var cXirr = fRow.CreateCell(1); cXirr.SetCellFormula("XIRR(A1:A5, B1:B5)");
            var cPmt = fRow.CreateCell(2); cPmt.SetCellFormula("PMT(0.08/12, 12, 10000)");
            var cRegexMatch = fRow.CreateCell(3); cRegexMatch.SetCellFormula("REGEXMATCH(\"INV-2026-0042\", \"^INV-\\d{4}-\\d{4}$\")");
            var cRegexExtract = fRow.CreateCell(4); cRegexExtract.SetCellFormula("REGEXEXTRACT(\"Order #98765 confirmed\", \"#(\\d+)\")");
            var cRegexReplace = fRow.CreateCell(5); cRegexReplace.SetCellFormula("REGEXREPLACE(\"a-1-b-2\", \"\\d\", \"X\")");

            // Stats: FORECAST.LINEAR, PERCENTILE.INC, STDEV.S, CORREL
            var sRow = fin.CreateRow(7);
            sRow.CreateCell(0).SetCellValue(10); sRow.CreateCell(1).SetCellValue(1);
            var sRow2 = fin.CreateRow(8);
            sRow2.CreateCell(0).SetCellValue(20); sRow2.CreateCell(1).SetCellValue(2);
            var sRow3 = fin.CreateRow(9);
            sRow3.CreateCell(0).SetCellValue(30); sRow3.CreateCell(1).SetCellValue(3);

            var statOut = fin.CreateRow(11);
            var cForecast = statOut.CreateCell(0); cForecast.SetCellFormula("FORECAST.LINEAR(5, A8:A10, B8:B10)");
            var cPct = statOut.CreateCell(1); cPct.SetCellFormula("PERCENTILE.INC(A8:A10, 0.5)");
            var cStdev = statOut.CreateCell(2); cStdev.SetCellFormula("STDEV.S(A8:A10)");
            var cCorrel = statOut.CreateCell(3); cCorrel.SetCellFormula("CORREL(A8:A10, B8:B10)");

            FormulaEvaluationPreWriteAction.EvaluateWorkbook(wb);

            // Assert LAMBDA & Functional
            Assert.Equal(47.0, sheet.GetRow(4).GetCell(0).NumericCellValue, 5);
            Assert.Equal(20.0, sheet.GetRow(5).GetCell(0).NumericCellValue, 5);
            Assert.Equal(40.0, sheet.GetRow(6).GetCell(0).NumericCellValue, 5);
            Assert.Equal(60.0, sheet.GetRow(7).GetCell(0).NumericCellValue, 5);
            Assert.Equal(60.0, sheet.GetRow(9).GetCell(0).NumericCellValue, 5);
            Assert.Equal(10.0, sheet.GetRow(10).GetCell(0).NumericCellValue, 5);
            Assert.Equal(30.0, sheet.GetRow(11).GetCell(0).NumericCellValue, 5);
            Assert.Equal(60.0, sheet.GetRow(12).GetCell(0).NumericCellValue, 5);
            Assert.Equal(12.0, sheet.GetRow(14).GetCell(0).NumericCellValue, 5);
            Assert.Equal(23.0, sheet.GetRow(15).GetCell(0).NumericCellValue, 5);
            Assert.Equal(34.0, sheet.GetRow(16).GetCell(0).NumericCellValue, 5);
            Assert.Equal(4.0, sheet.GetRow(19).GetCell(1).NumericCellValue, 5);
            Assert.Equal("#CALC!", sheet.GetRow(21).GetCell(0).StringCellValue);

            // Assert Financial, Regex, Stats
            Assert.InRange(cXnpv.NumericCellValue, 2080.0, 2095.0);
            Assert.InRange(cXirr.NumericCellValue, 0.370, 0.376);
            Assert.InRange(cPmt.NumericCellValue, -870.5, -869.0);
            Assert.True(cRegexMatch.BooleanCellValue);
            Assert.Equal("98765", cRegexExtract.StringCellValue);
            Assert.Equal("a-X-b-X", cRegexReplace.StringCellValue);
            Assert.Equal(50.0, cForecast.NumericCellValue, 4);
            Assert.Equal(20.0, cPct.NumericCellValue, 4);
            Assert.Equal(10.0, cStdev.NumericCellValue, 4);
            Assert.Equal(1.0, cCorrel.NumericCellValue, 4);
        }

        [Fact]
        public void Tc05_BarcodesV2_GeneratesValidPngForEan13UpcAGs1128DataMatrixAndPdf417()
        {
            var cases = new (string Format, string Payload)[]
            {
                ("EAN13", "590123412345"),      // 12 digits -> auto check digit 7
                ("EAN-13", "5901234123457"),    // 13 digits valid check digit
                ("UPCA", "03600029145"),        // 11 digits -> auto check digit 2
                ("UPC-A", "036000291452"),      // 12 digits valid check digit
                ("GS1-128", "(01)09506000134352(17)271231"),
                ("DataMatrix", "JXLS-DM-2026-001"),
                ("PDF417", "JXLS.NET PDF417 Enterprise Shipping Label #42")
            };

            foreach (var (format, payload) in cases)
            {
                byte[] png = BarcodeCommand.GenerateBarcodePng(payload, format);
                Assert.True(png.Length > 100, $"Expected non-empty PNG for {format}");
                // Verify PNG magic signature 89 50 4E 47 0D 0A 1A 0A
                Assert.Equal(0x89, png[0]);
                Assert.Equal(0x50, png[1]);
                Assert.Equal(0x4E, png[2]);
                Assert.Equal(0x47, png[3]);
            }

            // Invalid EAN-13 check digit must throw JxlsException
            Assert.Throws<JxlsException>(() => BarcodeCommand.GenerateBarcodePng("5901234123450", "EAN13"));
            // Invalid UPC-A check digit must throw JxlsException
            Assert.Throws<JxlsException>(() => BarcodeCommand.GenerateBarcodePng("036000291459", "UPCA"));
        }
    }
}
