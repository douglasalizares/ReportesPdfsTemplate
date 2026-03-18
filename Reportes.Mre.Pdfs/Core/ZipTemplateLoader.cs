using System.IO.Compression;
using System.Text;

namespace Reportes.Mre.Pdfs.Core
{
    /// <summary>
    /// Carga plantillas HTML desde un archivo ZIP.
    /// El ZIP debe contener exactamente 3 archivos:
    ///   - plantilla-body.html   → cuerpo del documento con marcadores Aspose
    ///   - plantilla-header.html → header HTML standalone (repetido en cada página)
    ///   - plantilla-footer.html → footer HTML standalone (puede estar vacío)
    /// </summary>
    internal class ZipTemplateLoader
    {
        /// <summary>
        /// Extrae los 3 archivos HTML del ZIP.
        /// </summary>
        public (string BodyHtml, string HeaderHtml, string FooterHtml) LoadFromZip(string zipPath)
        {
            if (!File.Exists(zipPath))
                throw new FileNotFoundException($"No se encontró el archivo ZIP: {zipPath}", zipPath);

            string bodyHtml = "";
            string headerHtml = "";
            string footerHtml = "";

            using var stream = File.Open(zipPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var archive = new ZipArchive(stream, ZipArchiveMode.Read);

            foreach (var entry in archive.Entries)
            {
                var name = entry.Name.ToLowerInvariant();

                if (name.Contains("body"))
                {
                    bodyHtml = ReadEntry(entry);
                }
                else if (name.Contains("header"))
                {
                    headerHtml = ReadEntry(entry);
                }
                else if (name.Contains("footer"))
                {
                    footerHtml = ReadEntry(entry);
                }
            }

            if (string.IsNullOrWhiteSpace(bodyHtml))
                throw new InvalidOperationException(
                    "El archivo ZIP no contiene 'plantilla-body.html'. " +
                    "El ZIP debe contener: plantilla-body.html, plantilla-header.html, plantilla-footer.html");

            return (bodyHtml, headerHtml, footerHtml);
        }

        private string ReadEntry(ZipArchiveEntry entry)
        {
            using var entryStream = entry.Open();
            using var reader = new StreamReader(entryStream, Encoding.UTF8);
            return reader.ReadToEnd();
        }

        /// <summary>
        /// Prepara el body HTML como un documento HTML completo si no lo es.
        /// El body del ZIP puede ser solo un fragmento (sin html/head/body tags).
        /// </summary>
        public string EnsureCompleteHtml(string bodyHtml)
        {
            if (bodyHtml.TrimStart().StartsWith("<!DOCTYPE", StringComparison.OrdinalIgnoreCase) ||
                bodyHtml.TrimStart().StartsWith("<html", StringComparison.OrdinalIgnoreCase))
            {
                // Ya es un documento HTML completo
                return bodyHtml;
            }

            // Envolver el fragmento en un documento HTML completo
            var sb = new StringBuilder();
            sb.AppendLine("<!DOCTYPE html>");
            sb.AppendLine("<html><head><meta charset=\"utf-8\"/>");
            sb.AppendLine("</head><body>");
            sb.AppendLine(bodyHtml);
            sb.AppendLine("</body></html>");
            return sb.ToString();
        }

        /// <summary>
        /// Prepara el header HTML para usarse como header repetible de wkhtmltopdf.
        /// Si el HTML viene de un template Puppeteer/Playwright (con .pagina wrapper),
        /// se adapta eliminando paddings excesivos y ajustando para wkhtmltopdf.
        /// </summary>
        public string PrepareHeaderHtml(string headerHtml)
        {
            if (string.IsNullOrWhiteSpace(headerHtml))
                return "";

            // Si solo tiene comentarios HTML, está vacío
            var stripped = System.Text.RegularExpressions.Regex.Replace(headerHtml, @"<!--.*?-->", "",
                System.Text.RegularExpressions.RegexOptions.Singleline).Trim();
            if (string.IsNullOrWhiteSpace(stripped))
                return "";

            // Si es un documento HTML completo (de plantilla Puppeteer/Playwright),
            // adaptar para wkhtmltopdf: eliminar .pagina padding, ajustar body
            if (headerHtml.Contains("class=\"pagina\"") || headerHtml.Contains("class='pagina'"))
            {
                // Reemplazar el padding del .pagina para que funcione como header de wkhtmltopdf
                headerHtml = System.Text.RegularExpressions.Regex.Replace(
                    headerHtml,
                    @"\.pagina\s*\{[^}]*\}",
                    ".pagina { width: 100%; margin: 0; padding: 8px 10px 4px 10px; }");

                // Asegurar que body no tenga márgenes excesivos
                headerHtml = System.Text.RegularExpressions.Regex.Replace(
                    headerHtml,
                    @"body\s*\{([^}]*)\}",
                    "body { margin: 0; padding: 0; font-family: 'Tw Cen MT', 'Century Gothic', Arial, sans-serif; font-size: 8pt; }");

                return headerHtml;
            }

            // Si ya es un documento completo sin .pagina, retornar tal cual
            if (headerHtml.TrimStart().StartsWith("<!DOCTYPE", StringComparison.OrdinalIgnoreCase) ||
                headerHtml.TrimStart().StartsWith("<html", StringComparison.OrdinalIgnoreCase))
            {
                return headerHtml;
            }

            // Si es solo un fragmento, envolver en documento completo
            var sb = new StringBuilder();
            sb.AppendLine("<!DOCTYPE html>");
            sb.AppendLine("<html><head><meta charset=\"utf-8\"/></head><body style=\"margin:0;padding:8px 10px;\">");
            sb.AppendLine(headerHtml);
            sb.AppendLine("</body></html>");
            return sb.ToString();
        }
    }
}
