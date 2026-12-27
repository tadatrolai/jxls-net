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

        /// <summary>
        /// Registers the <c>jx:barcode</c> command (<see cref="BarcodeCommand"/>) for pure-managed 1D barcode rendering (Code128, Code39).
        /// </summary>
        public static JxlsNpoiTemplateFillerBuilder WithBarcode(this JxlsNpoiTemplateFillerBuilder builder)
        {
            if (builder == null) throw new ArgumentNullException(nameof(builder));
            return builder.WithCommand(BarcodeCommand.CommandName, typeof(BarcodeCommand));
        }
    }
}
