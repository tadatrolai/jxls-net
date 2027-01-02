using System.Linq;
using Jxls.Npoi.Calculation;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class DynamicArrayAndAuditorTests
    {
        [Fact]
        public void DynamicArrays_UniqueSortFilterSequenceTextSplitStackLetXMatch_SpillCorrectly()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Data");

            // Source table A1:B5
            var rows = new (string Dept, double Sales)[]
            {
                ("Sales", 150),
                ("Engineering", 300),
                ("Sales", 200),
                ("HR", 80),
                ("Engineering", 250)
            };
            for (int i = 0; i < rows.Length; i++)
            {
                var r = sheet.CreateRow(i);
                r.CreateCell(0).SetCellValue(rows[i].Dept);
                r.CreateCell(1).SetCellValue(rows[i].Sales);
            }

            // D1: =SORT(UNIQUE(A1:A5)) -> Engineering, HR, Sales
            sheet.GetRow(0).CreateCell(3).SetCellFormula("SORT(UNIQUE(A1:A5))");

            // F1: =LET(hi, FILTER(A1:B5, B1:B5>=200), SORT(hi, 2, -1))
            // Expected 3 rows sorted descending by sales: (Engineering, 300), (Engineering, 250), (Sales, 200)
            DynamicArrayEvaluator.SetDynamicArrayFormula(
                sheet.GetRow(0).CreateCell(5),
                "LET(hi, FILTER(A1:B5, B1:B5>=200), SORT(hi, 2, -1))");

            // I1: =SEQUENCE(2, 3, 10, 5) -> [10,15,20; 25,30,35]
            sheet.GetRow(0).CreateCell(8).SetCellFormula("SEQUENCE(2, 3, 10, 5)");

            // M1: =TEXTSPLIT("A,B;C,D", ",", ";") -> [A,B; C,D]
            sheet.GetRow(0).CreateCell(12).SetCellFormula("TEXTSPLIT(\"A,B;C,D\", \",\", \";\")");

            // P1: =XMATCH("HR", A1:A5) -> 4
            sheet.GetRow(0).CreateCell(15).SetCellFormula("XMATCH(\"HR\", A1:A5)");

            // R1: =VSTACK(A1:A2, A4:A4) -> Sales, Engineering, HR
            sheet.GetRow(0).CreateCell(17).SetCellFormula("VSTACK(A1:A2, A4:A4)");

            // T1: =HSTACK(A1:A2, B1:B2) -> 2x2
            sheet.GetRow(0).CreateCell(19).SetCellFormula("HSTACK(A1:A2, B1:B2)");

            int count = DynamicArrayEvaluator.EvaluateWorkbook(wb);
            Assert.Equal(7, count);

            // Assert SORT(UNIQUE)
            Assert.Equal("Engineering", sheet.GetRow(0).GetCell(3).StringCellValue);
            Assert.Equal("HR", sheet.GetRow(1).GetCell(3).StringCellValue);
            Assert.Equal("Sales", sheet.GetRow(2).GetCell(3).StringCellValue);

            // Assert LET + FILTER + SORT
            Assert.Equal("Engineering", sheet.GetRow(0).GetCell(5).StringCellValue);
            Assert.Equal(300.0, sheet.GetRow(0).GetCell(6).NumericCellValue);
            Assert.Equal("Engineering", sheet.GetRow(1).GetCell(5).StringCellValue);
            Assert.Equal(250.0, sheet.GetRow(1).GetCell(6).NumericCellValue);
            Assert.Equal("Sales", sheet.GetRow(2).GetCell(5).StringCellValue);
            Assert.Equal(200.0, sheet.GetRow(2).GetCell(6).NumericCellValue);

            // Assert SEQUENCE(2, 3, 10, 5)
            Assert.Equal(10.0, sheet.GetRow(0).GetCell(8).NumericCellValue);
            Assert.Equal(20.0, sheet.GetRow(0).GetCell(10).NumericCellValue);
            Assert.Equal(25.0, sheet.GetRow(1).GetCell(8).NumericCellValue);
            Assert.Equal(35.0, sheet.GetRow(1).GetCell(10).NumericCellValue);

            // Assert TEXTSPLIT
            Assert.Equal("A", sheet.GetRow(0).GetCell(12).StringCellValue);
            Assert.Equal("B", sheet.GetRow(0).GetCell(13).StringCellValue);
            Assert.Equal("C", sheet.GetRow(1).GetCell(12).StringCellValue);
            Assert.Equal("D", sheet.GetRow(1).GetCell(13).StringCellValue);

            // Assert XMATCH
            Assert.Equal(4.0, sheet.GetRow(0).GetCell(15).NumericCellValue);

            // Assert VSTACK & HSTACK
            Assert.Equal("HR", sheet.GetRow(2).GetCell(17).StringCellValue);
            Assert.Equal(300.0, sheet.GetRow(1).GetCell(20).NumericCellValue);
        }

        [Fact]
        public void DynamicArrays_SpillCollision_ReportsSpillError()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Spill");
            sheet.CreateRow(0).CreateCell(0).SetCellFormula("SEQUENCE(3, 1, 1, 1)");
            sheet.CreateRow(1).CreateCell(0).SetCellValue("Blocker");

            var res = DynamicArrayEvaluator.EvaluateCell(wb, sheet, sheet.GetRow(0).GetCell(0));
            Assert.True(res.IsDynamicArray);
            Assert.True(res.IsSpillBlocked);
            Assert.Equal("#SPILL!", res.Error);
            Assert.Equal("#SPILL!", sheet.GetRow(0).GetCell(0).StringCellValue);
            Assert.Equal("Blocker", sheet.GetRow(1).GetCell(0).StringCellValue);
        }

        [Fact]
        public void FormulaAuditor_DetectsPrecedentsDependentsCircularRefsAndErrors()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Model");

            // Circular reference: A1 = B1 + 1, B1 = A1 + 1
            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellFormula("B1+1");
            r0.CreateCell(1).SetCellFormula("A1+1");

            // Valid dependency chain: A2 = 10, B2 = A2 * 2, C2 = B2 + 5
            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue(10);
            r1.CreateCell(1).SetCellFormula("A2*2");
            r1.CreateCell(2).SetCellFormula("B2+5");

            // Formula error: D2 = 100 / 0 -> #DIV/0!
            r1.CreateCell(3).SetCellFormula("100/0");

            var report = JxlsFormulaAuditor.Audit(wb, evaluateFormulas: true);

            Assert.Equal(5, report.TotalFormulaCells);
            Assert.True(report.HasIssues);

            // Precedents & Dependents
            Assert.Contains("Model!A2", report.GetPrecedents("Model!B2"));
            Assert.Contains("Model!B2", report.GetDependents("Model!A2"));
            Assert.Contains("Model!C2", report.GetDependents("Model!B2"));

            // Circular reference detected
            Assert.Single(report.CircularReferences);
            var cycle = report.CircularReferences[0];
            Assert.Contains("Model!A1", cycle);
            Assert.Contains("Model!B1", cycle);

            // #DIV/0! error detected
            Assert.Contains(report.Errors, e => e.CellAddress == "Model!D2" && e.ErrorCode == "#DIV/0!");
        }
    }
}
