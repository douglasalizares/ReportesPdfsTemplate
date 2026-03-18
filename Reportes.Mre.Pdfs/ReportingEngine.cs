using Reportes.Mre.Pdfs.Core;

namespace Reportes.Mre.Pdfs
{
    /// <summary>
    /// Motor de reportes que procesa plantillas con datos.
    /// Compatible con el contrato de Aspose.Words.Reporting.ReportingEngine.
    ///
    /// Uso:
    ///   ReportingEngine engine = new ReportingEngine();
    ///   engine.BuildReport(doc, dataSource, "data");
    /// </summary>
    public class ReportingEngine
    {
        private readonly TemplateProcessor _templateProcessor;

        public ReportingEngine()
        {
            _templateProcessor = new TemplateProcessor();
        }

        /// <summary>
        /// Procesa la plantilla del documento con los datos proporcionados.
        /// Resuelve campos simples, foreach loops y cellMerge.
        /// </summary>
        /// <param name="doc">Documento con plantilla HTML/Scriban cargada.</param>
        /// <param name="dataSource">Objeto con los datos para rellenar la plantilla.</param>
        /// <param name="dataSourceName">Nombre del datasource en la plantilla (ej: "data").</param>
        /// <exception cref="ArgumentNullException">Si doc o dataSource son null.</exception>
        /// <exception cref="InvalidOperationException">Si hay error en el procesamiento.</exception>
        public void BuildReport(Document doc, object dataSource, string dataSourceName)
        {
            if (doc == null)
                throw new ArgumentNullException(nameof(doc));

            if (dataSource == null)
                throw new ArgumentNullException(nameof(dataSource));

            if (string.IsNullOrEmpty(dataSourceName))
                throw new ArgumentException("El nombre del datasource no puede estar vacío.", nameof(dataSourceName));

            if (string.IsNullOrEmpty(doc.HtmlTemplate))
                throw new InvalidOperationException(
                    "El documento no tiene una plantilla HTML cargada. Verifique que el DOCX se procesó correctamente.");

            try
            {
                // Paso 1: Procesar plantilla Scriban con los datos
                var renderedHtml = _templateProcessor.Process(doc.HtmlTemplate, dataSource, dataSourceName);

                // Paso 2: Aplicar cellMerge (colspan) en el HTML renderizado
                renderedHtml = AsposeTemplateSyntaxParser.ApplyCellMerge(renderedHtml);

                // Paso 3: Asignar resultado al documento
                doc.RenderedHtml = renderedHtml;
            }
            catch (Exception ex) when (ex is not ArgumentNullException && ex is not ArgumentException)
            {
                throw new InvalidOperationException(
                    $"Error al procesar el reporte con datasource '{dataSourceName}': {ex.Message}", ex);
            }
        }
    }
}
