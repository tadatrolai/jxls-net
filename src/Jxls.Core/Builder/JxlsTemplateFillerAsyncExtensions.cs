using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;

namespace Jxls.Builder
{
    /// <summary>
    /// Asynchronous helpers for <see cref="JxlsTemplateFiller"/>.
    /// </summary>
    public static class JxlsTemplateFillerAsyncExtensions
    {
        /// <summary>
        /// Runs <see cref="JxlsTemplateFiller.Fill"/> asynchronously on a background task with cancellation support.
        /// </summary>
        public static Task FillAsync(
            this JxlsTemplateFiller filler,
            IDictionary<string, object?> data,
            IJxlsOutput output,
            CancellationToken cancellationToken = default)
        {
            if (filler == null) throw new ArgumentNullException(nameof(filler));
            if (data == null) throw new ArgumentNullException(nameof(data));
            if (output == null) throw new ArgumentNullException(nameof(output));

            cancellationToken.ThrowIfCancellationRequested();
            return Task.Run(() =>
            {
                cancellationToken.ThrowIfCancellationRequested();
                filler.Fill(data, output);
            }, cancellationToken);
        }

#if NET8_0_OR_GREATER
        /// <summary>
        /// Materializes an <see cref="IAsyncEnumerable{T}"/> into <paramref name="itemsKey"/> and fills the template asynchronously.
        /// </summary>
        public static async Task FillAsync<T>(
            this JxlsTemplateFiller filler,
            string itemsKey,
            IAsyncEnumerable<T> items,
            IJxlsOutput output,
            IDictionary<string, object?>? extraData = null,
            CancellationToken cancellationToken = default)
        {
            if (filler == null) throw new ArgumentNullException(nameof(filler));
            if (string.IsNullOrEmpty(itemsKey)) throw new ArgumentException("Items key cannot be null or empty.", nameof(itemsKey));
            if (items == null) throw new ArgumentNullException(nameof(items));
            if (output == null) throw new ArgumentNullException(nameof(output));

            var list = new List<T>();
            await foreach (var item in items.WithCancellation(cancellationToken).ConfigureAwait(false))
            {
                list.Add(item);
            }

            var data = extraData != null
                ? new Dictionary<string, object?>(extraData)
                : new Dictionary<string, object?>();
            data[itemsKey] = list;

            await filler.FillAsync(data, output, cancellationToken).ConfigureAwait(false);
        }
#endif
    }
}
