using System;
using Jxls.Transform.Npoi;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.DependencyInjection.Extensions;

namespace Jxls.Extensions.DependencyInjection
{
    /// <summary>
    /// Extension methods for registering Jxls.Net services in <see cref="IServiceCollection"/>.
    /// </summary>
    public static class JxlsServiceCollectionExtensions
    {
        /// <summary>
        /// Registers <see cref="IJxlsReportService"/> backed by <see cref="JxlsNpoiReportService"/>.
        /// </summary>
        public static IServiceCollection AddJxlsNpoi(
            this IServiceCollection services,
            Action<JxlsNpoiTemplateFillerBuilder>? configure = null)
        {
            if (services == null) throw new ArgumentNullException(nameof(services));

            services.TryAddSingleton<IJxlsReportService>(_ => new JxlsNpoiReportService(configure));
            return services;
        }
    }
}
