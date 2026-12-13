using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;

namespace Jxls.Extensions.DependencyInjection
{
    /// <summary>
    /// High-level service for filling Excel templates using Jxls.Npoi in DI-enabled applications.
    /// </summary>
    public interface IJxlsReportService
    {
        /// <summary>
        /// Fills <paramref name="templateStream"/> with <paramref name="data"/> and writes the result to <paramref name="outputStream"/>.
        /// </summary>
        void Fill(Stream templateStream, IDictionary<string, object?> data, Stream outputStream);

        /// <summary>
        /// Fills <paramref name="templateStream"/> with <paramref name="data"/> and returns the generated workbook bytes.
        /// </summary>
        byte[] FillToBytes(Stream templateStream, IDictionary<string, object?> data);

        /// <summary>
        /// Asynchronously fills <paramref name="templateStream"/> with <paramref name="data"/> and returns the generated workbook bytes.
        /// </summary>
        Task<byte[]> FillToBytesAsync(
            Stream templateStream,
            IDictionary<string, object?> data,
            CancellationToken cancellationToken = default);
    }
}
