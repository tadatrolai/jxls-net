using System;
#if NET8_0_OR_GREATER
using System.Diagnostics;
#endif

namespace Jxls.Npoi.Batch
{
    /// <summary>
    /// OpenTelemetry-compatible <c>ActivitySource</c> wrapper for Jxls.Net batch and template operations.
    /// Zero-cost when no listener is subscribed; no extra NuGet dependencies required on <c>netstandard2.0</c>.
    /// </summary>
    public static class JxlsTelemetry
    {
        public const string ActivitySourceName = "Jxls.Net";

#if NET8_0_OR_GREATER
        public static readonly ActivitySource Source = new(ActivitySourceName, "5.1.0");
#endif

        internal static IDisposable? StartBatchActivity(string operationName, int itemCount)
        {
#if NET8_0_OR_GREATER
            var activity = Source.StartActivity(operationName, ActivityKind.Internal);
            activity?.SetTag("jxls.batch.count", itemCount);
            return activity;
#else
            return null;
#endif
        }
    }
}
