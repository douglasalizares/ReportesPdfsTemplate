namespace Reportes.Mre.Pdfs.Models
{
    /// <summary>
    /// Contexto que mantiene el estado a lo largo del pipeline de conversión:
    /// DOCX → HTML Template → HTML con datos → PDF
    /// </summary>
    internal class ConversionContext
    {
        /// <summary>
        /// Ruta del archivo DOCX de origen.
        /// </summary>
        public string DocxPath { get; set; } = string.Empty;

        /// <summary>
        /// HTML generado a partir del DOCX, con marcadores de plantilla Aspose preservados.
        /// </summary>
        public string RawHtmlFromDocx { get; set; } = string.Empty;

        /// <summary>
        /// HTML con marcadores convertidos de sintaxis Aspose a sintaxis Scriban.
        /// </summary>
        public string ScribanTemplate { get; set; } = string.Empty;

        /// <summary>
        /// HTML final con datos del dataSource ya resueltos.
        /// </summary>
        public string RenderedHtml { get; set; } = string.Empty;

        /// <summary>
        /// HTML del encabezado del documento (header del DOCX), como HTML completo standalone.
        /// Se usa como header repetible en cada página del PDF.
        /// </summary>
        public string HeaderHtml { get; set; } = string.Empty;

        /// <summary>
        /// Ruta de salida del PDF generado.
        /// </summary>
        public string OutputPath { get; set; } = string.Empty;
    }
}
