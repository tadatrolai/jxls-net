using System;
using Jxls.Npoi.Calculation;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class GoalSeekAndWhatIfTests
    {
        [Fact]
        public void GoalSeek_LinearAndNonLinearFinancialFormula_ConvergesAccurately()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Loan");

            // Linear check: A1 = input, B1 = 3*A1 + 12 -> target 57 => A1 = 15
            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue(1.0);
            r0.CreateCell(1).SetCellFormula("3*A1+12");

            var linRes = JxlsGoalSeek.Solve(wb, "Loan!B1", 57.0, "Loan!A1");
            Assert.True(linRes.Converged);
            Assert.True(linRes.ResidualError < 1e-6);
            Assert.Equal(15.0, linRes.SolutionValue, 5);
            Assert.Equal(15.0, sheet.GetRow(0).GetCell(0).NumericCellValue, 5);

            // Non-linear financial PMT check:
            // Principal = 100,000 (A2), Term = 60 months (B2), Annual Rate = C2 (initial 0.05)
            // Monthly payment D2 = PMT(C2/12, B2, -A2)
            // Find annual interest rate so monthly payment == 2000.00
            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue(100000.0);
            r1.CreateCell(1).SetCellValue(60.0);
            r1.CreateCell(2).SetCellValue(0.05);
            r1.CreateCell(3).SetCellFormula("PMT(C2/12, B2, -A2)");

            var pmtRes = JxlsGoalSeek.Solve(wb, "Loan!D2", 2000.0, "Loan!C2", new GoalSeekOptions
            {
                InitialGuess = 0.05,
                MinValue = 0.0001,
                MaxValue = 0.5,
                Tolerance = 1e-7
            });

            Assert.True(pmtRes.Converged);
            Assert.True(pmtRes.ResidualError < 1e-6);
            Assert.InRange(pmtRes.SolutionValue, 0.074, 0.075); // ~7.420% APR
            Assert.Equal(2000.0, pmtRes.AchievedTargetValue, 5);
        }

        [Fact]
        public void WhatIfSolver_OneAndTwoVariableTables_ComputeMatrixAndRestoreOriginals()
        {
            using var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("Sensitivity");

            // Principal = 100,000 (A1), Rate = 0.06 (B1), Months = 36 (C1), Monthly Payment = PMT(B1/12, C1, -A1) (D1)
            var r0 = sheet.CreateRow(0);
            r0.CreateCell(0).SetCellValue(100000.0);
            r0.CreateCell(1).SetCellValue(0.06);
            r0.CreateCell(2).SetCellValue(36.0);
            r0.CreateCell(3).SetCellFormula("PMT(B1/12, C1, -A1)");

            // 1-Variable test: vary Rate (B1)
            double[] rates = { 0.04, 0.05, 0.06, 0.07, 0.08 };
            var oneVar = JxlsWhatIfSolver.RunOneVariableTable(wb, "Sensitivity!B1", rates, "Sensitivity!D1");
            Assert.Equal(5, oneVar.PrimaryOutputs.Length);
            Assert.True(oneVar.PrimaryOutputs[4] > oneVar.PrimaryOutputs[0]);
            Assert.Equal(0.06, sheet.GetRow(0).GetCell(1).NumericCellValue, 8); // Original restored

            // 2-Variable test: 5 rates x 4 terms = 20 cells
            double[] terms = { 12, 24, 36, 48 };
            var twoVar = JxlsWhatIfSolver.RunTwoVariableTable(
                wb,
                rowInputCellRef: "Sensitivity!B1",
                rowValues: rates,
                colInputCellRef: "Sensitivity!C1",
                colValues: terms,
                outputCellRef: "Sensitivity!D1");

            Assert.Equal(5, twoVar.Results.GetLength(0));
            Assert.Equal(4, twoVar.Results.GetLength(1));
            // Higher rate => higher monthly payment; longer term => lower monthly payment
            Assert.True(twoVar.Results[4, 0] > twoVar.Results[0, 0]);
            Assert.True(twoVar.Results[2, 3] < twoVar.Results[2, 0]);

            // Original inputs must be restored intact
            Assert.Equal(0.06, sheet.GetRow(0).GetCell(1).NumericCellValue, 8);
            Assert.Equal(36.0, sheet.GetRow(0).GetCell(2).NumericCellValue, 8);

            // Verify WriteTwoVariableTableToSheet
            JxlsWhatIfSolver.WriteTwoVariableTableToSheet(sheet, 3, 0, twoVar, "Rate \\ Term");
            Assert.Equal("Rate \\ Term", sheet.GetRow(3).GetCell(0).StringCellValue);
            Assert.Equal(12.0, sheet.GetRow(3).GetCell(1).NumericCellValue);
            Assert.Equal(0.04, sheet.GetRow(4).GetCell(0).NumericCellValue);
            Assert.Equal(twoVar.Results[0, 0], sheet.GetRow(4).GetCell(1).NumericCellValue, 6);
        }
    }
}
