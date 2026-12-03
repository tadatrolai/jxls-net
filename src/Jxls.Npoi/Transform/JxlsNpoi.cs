using System.Collections.Generic;
using System.IO;
using Jxls.Builder;
using Jxls.Common;

namespace Jxls.Transform.Npoi
{
    public static class JxlsNpoi
    {
        public static void Fill(Stream template, JxlsStreaming streaming, IDictionary<string, object?> data, string outputFilePath)
        {
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithStreaming(streaming)
                .WithTemplate(template)
                .BuildAndFill(data, outputFilePath);
        }

        public static void Fill(Stream template, JxlsStreaming streaming, IDictionary<string, object?> data, FileInfo outputFile)
        {
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithStreaming(streaming)
                .WithTemplate(template)
                .BuildAndFill(data, outputFile);
        }

        public static void Fill(Stream template, JxlsStreaming streaming, IDictionary<string, object?> data, Stream outputStream)
        {
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithStreaming(streaming)
                .WithTemplate(template)
                .BuildAndFill(data, new JxlsOutputStream(outputStream));
        }

        /// <summary>
        /// Creates an <see cref="NpoiTransformer"/> directly for a template stream.
        /// </summary>
        public static NpoiTransformer CreateSimple(Stream template)
        {
            return (NpoiTransformer)new NpoiTransformerFactory().Create(
                template,
                new MemoryStream(),
                JxlsStreaming.StreamingOff,
                new List<ITemplateProcessor>(),
                new PoiExceptionLogger());
        }
    }
}
