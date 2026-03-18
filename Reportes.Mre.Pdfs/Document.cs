using Reportes.Mre.Pdfs.Core;
using Reportes.Mre.Pdfs.Models;

namespace Reportes.Mre.Pdfs
{
    /// <summary>
    /// Representa un documento basado en una plantilla DOCX o ZIP (HTML).
    /// Compatible con el contrato de Aspose.Words.Document.
    ///
    /// Uso con DOCX:
    ///   Document doc = new Document(@"Recursos\FORMATOFORMULARIO2024.docx");
    ///
    /// Uso con ZIP (plantilla HTML):
    ///   Document doc = new Document(@"Recursos\Plantilla.zip");
    ///
    /// Ambos soportan:
    ///   ReportingEngine engine = new ReportingEngine();
    ///   engine.BuildReport(doc, dataSource, "data");
    ///   doc.Save(@"C:\temp\output.pdf");
    /// </summary>
    public class Document
    {
        private readonly ConversionContext _context;
        private readonly PdfGenerator _pdfGenerator;

        internal string DocxPath => _context.DocxPath;
        internal string HtmlTemplate => _context.ScribanTemplate;

        internal string RenderedHtml
        {
            get => _context.RenderedHtml;
            set => _context.RenderedHtml = value;
        }

        internal string HeaderHtml => _context.HeaderHtml;

        /// <summary>
        /// Crea un Document a partir de un archivo DOCX o ZIP.
        ///   - .docx → se convierte a HTML via OpenXML, luego a PDF via DinkToPdf
        ///   - .zip  → contiene plantilla-body.html, plantilla-header.html, plantilla-footer.html
        /// </summary>
        /// <param name="filePath">Ruta al archivo DOCX o ZIP de plantilla.</param>
        public Document(string filePath)
        {
            if (string.IsNullOrEmpty(filePath))
                throw new ArgumentException("La ruta del archivo no puede estar vacía.", nameof(filePath));

            var resolvedPath = Path.IsPathRooted(filePath)
                ? filePath
                : Path.Combine(Directory.GetCurrentDirectory(), filePath);

            if (!File.Exists(resolvedPath))
                throw new FileNotFoundException($"No se encontró el archivo: {resolvedPath}", resolvedPath);

            _pdfGenerator = new PdfGenerator();
            _context = new ConversionContext { DocxPath = resolvedPath };

            var extension = Path.GetExtension(resolvedPath).ToLowerInvariant();

            try
            {
                if (extension == ".zip")
                {
                    LoadFromZip(resolvedPath);
                }
                else
                {
                    LoadFromDocx(resolvedPath);
                }
            }
            catch (Exception ex) when (ex is not FileNotFoundException)
            {
                throw new InvalidOperationException(
                    $"Error al procesar la plantilla '{resolvedPath}': {ex.Message}", ex);
            }
        }

        /// <summary>
        /// Pipeline DOCX: OpenXML → HTML → Scriban template
        /// </summary>
        private void LoadFromDocx(string resolvedPath)
        {
            var converter = new DocxToHtmlConverter();
            var (bodyHtml, headerHtml) = converter.ConvertToHtml(resolvedPath);
            _context.RawHtmlFromDocx = bodyHtml;
            _context.HeaderHtml = headerHtml;
            _context.ScribanTemplate = AsposeTemplateSyntaxParser.ConvertToScriban(bodyHtml);
        }

        /// <summary>
        /// Pipeline ZIP: Extraer 3 HTMLs → convertir marcadores Aspose en body → Scriban template
        /// </summary>
        private void LoadFromZip(string resolvedPath)
        {
            var loader = new ZipTemplateLoader();
            var (bodyHtml, headerHtml, footerHtml) = loader.LoadFromZip(resolvedPath);

            // El body puede ser fragmento HTML — asegurar que sea documento completo
            bodyHtml = loader.EnsureCompleteHtml(bodyHtml);

            // El header ya es un HTML standalone completo (con logo base64, estilos, etc.)
            headerHtml = loader.PrepareHeaderHtml(headerHtml);

            _context.RawHtmlFromDocx = bodyHtml;
            _context.HeaderHtml = headerHtml;

            // Convertir marcadores Aspose del body HTML a Scriban
            // Los marcadores están HTML-encoded en el ZIP: &lt;&lt;[data.Campo]&gt;&gt;
            _context.ScribanTemplate = AsposeTemplateSyntaxParser.ConvertToScriban(bodyHtml);
        }

        /// <summary>
        /// Guarda el documento procesado como PDF.
        /// Si la ruta tiene extensión .docx, se reemplaza por .pdf.
        /// </summary>
        public void Save(string outputPath)
        {
            if (string.IsNullOrEmpty(RenderedHtml))
                throw new InvalidOperationException(
                    "No hay contenido renderizado. Ejecute ReportingEngine.BuildReport() antes de Save().");

            if (string.IsNullOrEmpty(outputPath))
                throw new ArgumentException("La ruta de salida no puede estar vacía.", nameof(outputPath));

            var finalPath = outputPath;
            if (Path.GetExtension(outputPath).Equals(".docx", StringComparison.OrdinalIgnoreCase))
            {
                finalPath = Path.ChangeExtension(outputPath, ".pdf");
            }

            var directory = Path.GetDirectoryName(finalPath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            try
            {
                _pdfGenerator.GeneratePdf(RenderedHtml, finalPath,
                    !string.IsNullOrWhiteSpace(HeaderHtml) ? HeaderHtml : null);
                _context.OutputPath = finalPath;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(
                    $"Error al generar el PDF en '{finalPath}': {ex.Message}", ex);
            }
        }
    }
}
