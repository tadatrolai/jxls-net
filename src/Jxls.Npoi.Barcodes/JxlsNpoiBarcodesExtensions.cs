using System;
using Jxls.Transform.Npoi;

namespace Jxls.Npoi.Barcodes
{
    /// <summary>
    /// Builder extension methods for registering QR code template commands on <see cref="JxlsNpoiTemplateFillerBuilder"/>.
    /// </summary>
    public static class JxlsNpoiBarcodesExtensions
    {
        /// <summary>
        /// Registers the <c>jx:qr</c> command (<see cref="QrCodeCommand"/>) for cross-platform PNG QR code rendering.
        /// </summary>
        public static JxlsNpoiTemplateFillerBuilder WithQrCode(this JxlsNpoiTemplateFillerBuilder builder)
        {
            if (builder == null) throw new ArgumentNullException(nameof(builder));
            return builder.WithCommand(QrCodeCommand.CommandName, typeof(QrCodeCommand));
        }
    }
}
