using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Jxls.Builder;
using Jxls.Transform.Npoi;

namespace Jxls.Extensions.DependencyInjection
{
    /// <summary>
    /// Default NPOI-backed implementation of <see cref="IJxlsReportService"/>.
    /// </summary>
    public sealed class JxlsNpoiReportService : IJxlsReportService
    {
        private readonly Action<JxlsNpoiTemplateFillerBuilder>? _configure;

        public JxlsNpoiReportService(Action<JxlsNpoiTemplateFillerBuilder>? configure = null)
        {
            _configure = configure;
        }

        public void Fill(Stream templateStream, IDictionary<string, object?> data, Stream outputStream)
        {
            if (templateStream == null) throw new ArgumentNullException(nameof(templateStream));
            if (data == null) throw new ArgumentNullException(nameof(data));
            if (outputStream == null) throw new ArgumentNullException(nameof(outputStream));

            var builder = JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateStream);
            _configure?.Invoke(builder);

            var filler = builder.Build();
            filler.Fill(data, new JxlsOutputStream(outputStream));
        }

        public byte[] FillToBytes(Stream templateStream, IDictionary<string, object?> data)
        {
            using var ms = new MemoryStream();
            Fill(templateStream, data, ms);
            return ms.ToArray();
        }

        public Task<byte[]> FillToBytesAsync(
            Stream templateStream,
            IDictionary<string, object?> data,
            CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return Task.Run(() =>
            {
                cancellationToken.ThrowIfCancellationRequested();
                return FillToBytes(templateStream, data);
            }, cancellationToken);
        }
    }
}
