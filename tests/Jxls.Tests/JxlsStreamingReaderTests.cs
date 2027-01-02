using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Jxls.Npoi.Reader;
using Jxls.Npoi.Reader.Streaming;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class JxlsStreamingReaderTests
    {
        private class OrderRecord
        {
            [ExcelColumn("Order ID")]
            public int OrderId { get; set; }

            [ExcelColumn("Customer")]
            public string Customer { get; set; } = string.Empty;

            public decimal Amount { get; set; }

            public bool Paid { get; set; }

            public DateTime CreatedAt { get; set; }
        }

        [Fact]
        public void ReadRows_LargeWorkbook_StreamsAllRowsWithTypedValuesAndSparseColumns()
        {
            const int totalRows = 10_000;
            using var ms = new MemoryStream();
            using (var wb = new SXSSFWorkbook(100))
            {
                var sheet = wb.CreateSheet("Orders");
                var dateStyle = wb.CreateCellStyle();
                dateStyle.DataFormat = wb.CreateDataFormat().GetFormat("yyyy-MM-dd");

                var header = sheet.CreateRow(0);
                header.CreateCell(0).SetCellValue("Order ID");
                header.CreateCell(1).SetCellValue("Customer");
                header.CreateCell(2).SetCellValue("Amount");
                header.CreateCell(3).SetCellValue("Paid");
                header.CreateCell(4).SetCellValue("CreatedAt");
                header.CreateCell(6).SetCellValue("SparseNote"); // intentionally skip col 5

                var baseDate = new DateTime(2027, 1, 1);
                for (int i = 1; i <= totalRows; i++)
                {
                    var r = sheet.CreateRow(i);
                    r.CreateCell(0).SetCellValue(i);
                    r.CreateCell(1).SetCellValue($"Customer #{i}");
                    r.CreateCell(2).SetCellValue(i * 12.5);
                    r.CreateCell(3).SetCellValue(i % 2 == 0);
                    var dateCell = r.CreateCell(4);
                    dateCell.SetCellValue(baseDate.AddDays(i % 365));
                    dateCell.CellStyle = dateStyle;
                    if (i % 100 == 0)
                    {
                        r.CreateCell(6).SetCellValue($"Milestone {i}");
                    }
                }

                wb.Write(ms, leaveOpen: true);
            }

            ms.Position = 0;
            var sheetNames = JxlsStreamingReader.GetSheetNames(ms);
            Assert.Equal(new[] { "Orders" }, sheetNames);

            ms.Position = 0;
            int count = 0;
            StreamingRow? row100 = null;
            StreamingRow? lastRow = null;

            foreach (var row in JxlsStreamingReader.ReadRows(ms, new StreamingReadOptions { LeaveOpen = true }))
            {
                count++;
                if (count == 100) row100 = row;
                lastRow = row;
            }

            Assert.Equal(totalRows, count);
            Assert.NotNull(row100);
            Assert.Equal(100, row100!.GetValue<int>("Order ID"));
            Assert.Equal("Customer #100", row100.GetValue<string>("Customer"));
            Assert.Equal(1250m, row100.GetValue<decimal>("Amount"));
            Assert.True(row100.GetValue<bool>("Paid"));
            Assert.Equal(new DateTime(2027, 1, 1).AddDays(100), row100.GetValue<DateTime>("CreatedAt"));
            Assert.Null(row100[5]);
            Assert.Equal("Milestone 100", row100.GetValue<string>("SparseNote"));

            Assert.NotNull(lastRow);
            Assert.Equal(totalRows, lastRow!.GetValue<int>(0));
        }

        [Fact]
        public async Task ReadAsync_TypedPocoMapping_AndCancellationToken_Works()
        {
            using var ms = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Data");
                var dateStyle = wb.CreateCellStyle();
                dateStyle.DataFormat = wb.CreateDataFormat().GetFormat("yyyy-MM-dd");

                var h = sheet.CreateRow(0);
                h.CreateCell(0).SetCellValue("Order ID");
                h.CreateCell(1).SetCellValue("Customer");
                h.CreateCell(2).SetCellValue("Amount");
                h.CreateCell(3).SetCellValue("Paid");
                h.CreateCell(4).SetCellValue("CreatedAt");

                for (int i = 1; i <= 50; i++)
                {
                    var r = sheet.CreateRow(i);
                    r.CreateCell(0).SetCellValue(1000 + i);
                    r.CreateCell(1).SetCellValue($"Client {i}");
                    r.CreateCell(2).SetCellValue(99.95 * i);
                    r.CreateCell(3).SetCellValue(i % 2 == 1);
                    var dc = r.CreateCell(4);
                    dc.SetCellValue(new DateTime(2027, 2, 1).AddDays(i));
                    dc.CellStyle = dateStyle;
                }
                wb.Write(ms, leaveOpen: true);
            }

            // Full async read
            ms.Position = 0;
            var list = new List<OrderRecord>();
            await foreach (var item in JxlsStreamingReader.ReadAsync<OrderRecord>(ms, new StreamingReadOptions { LeaveOpen = true }))
            {
                list.Add(item);
            }

            Assert.Equal(50, list.Count);
            Assert.Equal(1001, list[0].OrderId);
            Assert.Equal("Client 1", list[0].Customer);
            Assert.True(list[0].Paid);
            Assert.Equal(new DateTime(2027, 2, 2), list[0].CreatedAt);

            // Cooperative cancellation
            ms.Position = 0;
            using var cts = new CancellationTokenSource();
            int readBeforeCancel = 0;
            await Assert.ThrowsAsync<OperationCanceledException>(async () =>
            {
                await foreach (var _ in JxlsStreamingReader.ReadAsync<OrderRecord>(
                    ms, new StreamingReadOptions { LeaveOpen = true }, cts.Token))
                {
                    readBeforeCancel++;
                    if (readBeforeCancel == 5) cts.Cancel();
                }
            });
            Assert.Equal(5, readBeforeCancel);
        }
    }
}
