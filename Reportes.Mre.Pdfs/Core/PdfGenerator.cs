using DinkToPdf;
using DinkToPdf.Contracts;

namespace Reportes.Mre.Pdfs.Core
{
    /// <summary>
    /// Genera PDF a partir de HTML usando DinkToPdf (wrapper de wkhtmltopdf).
    /// Usa un SynchronizedConverter singleton para thread-safety.
    /// </summary>
    internal class PdfGenerator
    {
        private static readonly Lazy<SynchronizedConverter> ConverterInstance = new(() =>
        {
            // Cargar la DLL nativa de wkhtmltopdf
            LoadNativeLibrary();
            return new SynchronizedConverter(new PdfTools());
        });

        /// <summary>
        /// Convierte HTML a PDF y guarda en la ruta especificada.
        /// </summary>
        /// <param name="html">HTML completo (con estilos inline)</param>
        /// <param name="outputPath">Ruta de salida del PDF</param>
        /// <param name="headerHtml">HTML standalone para el header repetible en cada página (opcional)</param>
        public void GeneratePdf(string html, string outputPath, string? headerHtml = null)
        {
            if (string.IsNullOrEmpty(html))
                throw new ArgumentException("El HTML no puede estar vacío.", nameof(html));

            if (string.IsNullOrEmpty(outputPath))
                throw new ArgumentException("La ruta de salida no puede estar vacía.", nameof(outputPath));

            var converter = ConverterInstance.Value;

            // Si hay header HTML, guardarlo en archivo temporal para wkhtmltopdf
            string? headerTempFile = null;
            int topMargin = 12;
            if (!string.IsNullOrWhiteSpace(headerHtml))
            {
                headerTempFile = Path.Combine(Path.GetTempPath(), $"pdf_header_{Guid.NewGuid():N}.html");
                File.WriteAllText(headerTempFile, headerHtml, System.Text.Encoding.UTF8);
                topMargin = 45; // Margen superior amplio para el header repetible
            }

            try
            {
                var globalSettings = new GlobalSettings
                {
                    ColorMode = ColorMode.Color,
                    Orientation = Orientation.Portrait,
                    PaperSize = PaperKind.A4,
                    DPI = 300,
                    Margins = new MarginSettings
                    {
                        Top = topMargin,
                        Bottom = 12,
                        Left = 12,
                        Right = 12,
                        Unit = Unit.Millimeters
                    },
                    Out = outputPath
                };

                var headerSettings = new HeaderSettings
                {
                    FontSize = 7,
                    Line = false
                };

                // Si hay archivo de header, usarlo como header HTML repetible
                if (headerTempFile != null)
                {
                    headerSettings.HtmUrl = headerTempFile;
                    headerSettings.Spacing = 5;
                }

                var objectSettings = new ObjectSettings
                {
                    PagesCount = true,
                    HtmlContent = html,
                    WebSettings = new WebSettings
                    {
                        DefaultEncoding = "utf-8",
                        PrintMediaType = true,
                        EnableIntelligentShrinking = false,
                        MinimumFontSize = 7
                    },
                    HeaderSettings = headerSettings,
                    FooterSettings = new FooterSettings
                    {
                        FontSize = 7,
                        Center = "",
                        Line = false
                    }
                };

                var pdfDocument = new HtmlToPdfDocument
                {
                    GlobalSettings = globalSettings,
                    Objects = { objectSettings }
                };

                converter.Convert(pdfDocument);

                if (!File.Exists(outputPath))
                    throw new InvalidOperationException($"Error al generar el PDF. El archivo no fue creado: {outputPath}");
            }
            finally
            {
                // Limpiar archivo temporal del header
                if (headerTempFile != null && File.Exists(headerTempFile))
                {
                    try { File.Delete(headerTempFile); } catch { }
                }
            }
        }

        /// <summary>
        /// Convierte HTML a PDF y retorna los bytes en memoria.
        /// </summary>
        public byte[] GeneratePdfBytes(string html)
        {
            if (string.IsNullOrEmpty(html))
                throw new ArgumentException("El HTML no puede estar vacío.", nameof(html));

            var converter = ConverterInstance.Value;

            var globalSettings = new GlobalSettings
            {
                ColorMode = ColorMode.Color,
                Orientation = Orientation.Portrait,
                PaperSize = PaperKind.A4,
                DPI = 300,
                Margins = new MarginSettings
                {
                    Top = 15,
                    Bottom = 12,
                    Left = 12,
                    Right = 12,
                    Unit = Unit.Millimeters
                }
            };

            var objectSettings = new ObjectSettings
            {
                PagesCount = true,
                HtmlContent = html,
                WebSettings = new WebSettings
                {
                    DefaultEncoding = "utf-8",
                    PrintMediaType = true,
                    EnableIntelligentShrinking = false,
                    MinimumFontSize = 7
                }
            };

            var pdfDocument = new HtmlToPdfDocument
            {
                GlobalSettings = globalSettings,
                Objects = { objectSettings }
            };

            return converter.Convert(pdfDocument);
        }

        /// <summary>
        /// Intenta cargar la librería nativa de wkhtmltopdf desde múltiples ubicaciones.
        /// </summary>
        private static void LoadNativeLibrary()
        {
            // DinkToPdf busca la DLL nativa automáticamente en el directorio de la app.
            // Verificamos que exista en alguna ubicación conocida.
            var possiblePaths = new[]
            {
                Path.Combine(AppContext.BaseDirectory, "Native", "libwkhtmltox.dll"),
                Path.Combine(AppContext.BaseDirectory, "Native", "libwkhtmltox.so"),
                Path.Combine(AppContext.BaseDirectory, "Native", "libwkhtmltox.dylib"),
                Path.Combine(AppContext.BaseDirectory, "libwkhtmltox.dll"),
                Path.Combine(AppContext.BaseDirectory, "libwkhtmltox.so"),
                Path.Combine(AppContext.BaseDirectory, "libwkhtmltox.dylib"),
                Path.Combine(Directory.GetCurrentDirectory(), "libwkhtmltox.dll"),
                Path.Combine(Directory.GetCurrentDirectory(), "Native", "libwkhtmltox.dll"),
            };

            var found = possiblePaths.FirstOrDefault(File.Exists);

            if (found != null)
            {
                // Copiar al directorio base si no está ahí
                var targetName = Path.GetFileName(found);
                var targetPath = Path.Combine(AppContext.BaseDirectory, targetName);
                if (!File.Exists(targetPath) && found != targetPath)
                {
                    try
                    {
                        File.Copy(found, targetPath, true);
                    }
                    catch
                    {
                        // Si no se puede copiar, DinkToPdf intentará encontrarla por su cuenta
                    }
                }
            }

            // DinkToPdf carga la librería internamente vía P/Invoke.
            // Si no la encuentra, lanzará DllNotFoundException al momento de convertir.
        }
    }
}
