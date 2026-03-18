using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace Reportes.Mre.Pdfs.Core
{
    /// <summary>
    /// Convierte un documento DOCX (OpenXML) a HTML preservando estructura de tablas,
    /// estilos básicos y marcadores de plantilla Aspose.
    /// </summary>
    internal class DocxToHtmlConverter
    {
        private MainDocumentPart? _mainPart;
        private OpenXmlPart? _currentPart; // Part actual para resolver relaciones de imágenes

        /// <summary>
        /// Lee un archivo DOCX y genera HTML del body + header HTML separado.
        /// El header se genera como HTML standalone para usarse como header repetible en cada página.
        /// </summary>
        public (string BodyHtml, string HeaderHtml) ConvertToHtml(string docxPath)
        {
            if (!File.Exists(docxPath))
                throw new FileNotFoundException($"No se encontró el archivo DOCX: {docxPath}", docxPath);

            using var stream = File.Open(docxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var doc = WordprocessingDocument.Open(stream, false);

            _mainPart = doc.MainDocumentPart;
            var body = _mainPart?.Document?.Body;
            if (body == null || _mainPart == null)
                throw new InvalidOperationException("El documento DOCX no contiene un cuerpo válido.");

            // Extraer header y footer HTML (con su propio part para resolver imágenes)
            var headerContent = ConvertHeaderFooterParts(_mainPart.HeaderParts);
            var footerHtml = ConvertHeaderFooterParts(_mainPart.FooterParts);

            // Setear part principal para el body
            _currentPart = _mainPart;

            // === BODY HTML ===
            var sb = new StringBuilder();
            sb.AppendLine("<!DOCTYPE html>");
            sb.AppendLine("<html><head><meta charset=\"utf-8\"/>");
            sb.AppendLine("<style>");
            sb.AppendLine(GetBaseStyles());
            sb.AppendLine("</style>");
            sb.AppendLine("</head><body>");
            sb.AppendLine("<div class=\"document\">");

            foreach (var element in body.Elements())
            {
                if (element is Table table)
                {
                    sb.AppendLine(ConvertTable(table));
                }
                else if (element is Paragraph paragraph)
                {
                    sb.AppendLine(ConvertParagraph(paragraph));
                }
            }

            sb.AppendLine("</div>");

            if (!string.IsNullOrWhiteSpace(footerHtml))
            {
                sb.AppendLine("<div class=\"doc-footer\">");
                sb.AppendLine(footerHtml);
                sb.AppendLine("</div>");
            }

            sb.AppendLine("</body></html>");

            var bodyResult = MergeConsecutiveTags(sb.ToString());

            // === HEADER HTML (standalone, se repite en cada página) ===
            string headerResult = "";
            if (!string.IsNullOrWhiteSpace(headerContent))
            {
                var hb = new StringBuilder();
                hb.AppendLine("<!DOCTYPE html>");
                hb.AppendLine("<html><head><meta charset=\"utf-8\"/>");
                hb.AppendLine("<style>");
                hb.AppendLine(GetBaseStyles());
                hb.AppendLine("body { margin: 0; padding: 0 10px 2px 10px; }");
                hb.AppendLine("table { font-size: 7pt; margin-top: 10px; }");
                hb.AppendLine("td { font-size: 7pt; padding: 2px 4px; }");
                hb.AppendLine(".doc-header { border-bottom: 1px solid #999; padding-bottom: 3px; padding-top: 10px; }");
                hb.AppendLine("</style>");
                hb.AppendLine("</head><body>");
                hb.AppendLine("<div class=\"doc-header\">");
                hb.AppendLine(headerContent);
                hb.AppendLine("</div>");
                hb.AppendLine("</body></html>");
                headerResult = MergeConsecutiveTags(hb.ToString());
            }

            return (bodyResult, headerResult);
        }

        /// <summary>
        /// Convierte los HeaderParts o FooterParts de un documento a HTML.
        /// Extrae texto, tablas e imágenes (como base64 inline).
        /// </summary>
        private string ConvertHeaderFooterParts<T>(IEnumerable<T> parts)
            where T : OpenXmlPart
        {
            var sb = new StringBuilder();

            foreach (var part in parts)
            {
                // Setear el part actual para resolver imágenes
                _currentPart = part;

                OpenXmlElement? root = part switch
                {
                    HeaderPart hp => hp.Header,
                    FooterPart fp => fp.Footer,
                    _ => null
                };
                if (root == null) continue;

                foreach (var element in root.Elements())
                {
                    if (element is Paragraph p)
                    {
                        sb.AppendLine(ConvertParagraph(p));
                    }
                    else if (element is Table t)
                    {
                        sb.AppendLine(ConvertTable(t));
                    }
                }
            }

            return sb.ToString();
        }

        /// <summary>
        /// Extrae una imagen Drawing de un Run y la convierte a <img> con base64 inline.
        /// Usa _currentPart para resolver la relación de la imagen.
        /// </summary>
        private string ExtractDrawingFromRun(Run run)
        {
            var drawing = run.Descendants<Drawing>().FirstOrDefault();
            if (drawing == null) return "";

            var blip = drawing.Descendants<A.Blip>().FirstOrDefault();
            if (blip?.Embed?.Value == null || _currentPart == null) return "";

            try
            {
                var imagePart = _currentPart.GetPartById(blip.Embed.Value);
                using var imgStream = imagePart.GetStream();
                using var ms = new MemoryStream();
                imgStream.CopyTo(ms);
                var base64 = Convert.ToBase64String(ms.ToArray());
                var mimeType = imagePart.ContentType ?? "image/png";

                // Obtener dimensiones
                var extent = drawing.Descendants<DW.Extent>().FirstOrDefault();
                string sizeStyle = "";
                if (extent?.Cx?.Value != null && extent?.Cy?.Value != null)
                {
                    double widthPx = extent.Cx.Value * 96.0 / 914400.0;
                    double heightPx = extent.Cy.Value * 96.0 / 914400.0;
                    sizeStyle = $"width:{widthPx:F0}px;height:{heightPx:F0}px;";
                }

                return $"<img src=\"data:{mimeType};base64,{base64}\" style=\"{sizeStyle}max-width:100%;\" />";
            }
            catch
            {
                return "";
            }
        }

        private string ConvertTable(Table table)
        {
            var sb = new StringBuilder();
            var tableStyle = GetTableStyle(table);
            sb.AppendLine($"<table{tableStyle}>");

            // Extraer grid de columnas y convertir a porcentajes
            var grid = table.GetFirstChild<TableGrid>();
            if (grid != null)
            {
                var columns = grid.Elements<GridColumn>().ToList();
                // Calcular ancho total para convertir a porcentajes
                int totalTwips = 0;
                var colTwips = new List<int>();
                foreach (var col in columns)
                {
                    int tw = 0;
                    if (col.Width?.Value != null)
                        int.TryParse(col.Width.Value, out tw);
                    colTwips.Add(tw);
                    totalTwips += tw;
                }

                if (totalTwips > 0)
                {
                    sb.AppendLine("<colgroup>");
                    foreach (var tw in colTwips)
                    {
                        var pct = (tw * 100.0 / totalTwips);
                        sb.AppendLine($"<col style=\"width:{pct:F1}%;\"/>");
                    }
                    sb.AppendLine("</colgroup>");
                }
            }

            foreach (var row in table.Elements<TableRow>())
            {
                sb.AppendLine(ConvertTableRow(row));
            }

            sb.AppendLine("</table>");
            return sb.ToString();
        }

        private string ConvertTableRow(TableRow row)
        {
            var sb = new StringBuilder();
            var rowStyle = GetRowStyle(row);
            sb.AppendLine($"<tr{rowStyle}>");

            foreach (var cell in row.Elements<TableCell>())
            {
                sb.Append(ConvertTableCell(cell));
            }

            sb.AppendLine("</tr>");
            return sb.ToString();
        }

        private string ConvertTableCell(TableCell cell)
        {
            var sb = new StringBuilder();
            var cellProps = cell.TableCellProperties;
            var styles = new List<string>();
            var attrs = new StringBuilder();

            // Bordes de celda
            var borders = cellProps?.TableCellBorders;
            if (borders != null)
            {
                AppendBorderStyle(styles, borders.TopBorder, "top");
                AppendBorderStyle(styles, borders.BottomBorder, "bottom");
                AppendBorderStyle(styles, borders.LeftBorder, "left");
                AppendBorderStyle(styles, borders.RightBorder, "right");
            }

            // Color de fondo
            var shading = cellProps?.Shading;
            if (shading?.Fill?.Value != null && shading.Fill.Value != "auto")
            {
                styles.Add($"background-color:#{shading.Fill.Value}");
            }

            // Ancho de celda: no usar px fijo, las columnas <col> con % manejan el ancho

            // Alineación vertical
            var vAlign = cellProps?.TableCellVerticalAlignment;
            if (vAlign?.Val?.Value != null)
            {
                string align = "top";
                if (vAlign.Val.Value == TableVerticalAlignmentValues.Center)
                    align = "middle";
                else if (vAlign.Val.Value == TableVerticalAlignmentValues.Bottom)
                    align = "bottom";
                styles.Add($"vertical-align:{align}");
            }

            // Grid span (colspan)
            var gridSpan = cellProps?.GridSpan;
            if (gridSpan?.Val?.Value != null && gridSpan.Val.Value > 1)
            {
                attrs.Append($" colspan=\"{gridSpan.Val.Value}\"");
            }

            // Vertical merge (rowspan) — marcador
            var vMerge = cellProps?.VerticalMerge;
            if (vMerge != null)
            {
                if (vMerge.Val?.Value == MergedCellValues.Restart)
                {
                    attrs.Append(" data-vmerge=\"restart\"");
                }
                else
                {
                    attrs.Append(" data-vmerge=\"continue\"");
                }
            }

            var styleStr = styles.Count > 0 ? $" style=\"{string.Join(";", styles)}\"" : "";
            sb.Append($"<td{attrs}{styleStr}>");

            // Contenido de la celda
            var cellContent = new StringBuilder();
            foreach (var element in cell.Elements())
            {
                if (element is Paragraph p)
                {
                    cellContent.Append(ConvertParagraphInline(p));
                }
                else if (element is Table innerTable)
                {
                    cellContent.Append(ConvertTable(innerTable));
                }
            }

            sb.Append(cellContent.ToString().Trim());
            sb.AppendLine("</td>");

            return sb.ToString();
        }

        private string ConvertParagraph(Paragraph paragraph)
        {
            var content = GetParagraphContent(paragraph);
            if (string.IsNullOrWhiteSpace(content) && !ContainsTemplateMarkers(content))
                return "<p>&nbsp;</p>";

            var alignment = GetParagraphAlignment(paragraph);
            var styleAttr = !string.IsNullOrEmpty(alignment)
                ? $" style=\"text-align:{alignment}\""
                : "";

            return $"<p{styleAttr}>{content}</p>";
        }

        private string ConvertParagraphInline(Paragraph paragraph)
        {
            var content = GetParagraphContent(paragraph);
            var alignment = GetParagraphAlignment(paragraph);

            if (string.IsNullOrWhiteSpace(content) && !ContainsTemplateMarkers(content))
                return "";

            var styleAttr = !string.IsNullOrEmpty(alignment)
                ? $" style=\"text-align:{alignment}\""
                : "";

            return $"<div{styleAttr}>{content}</div>";
        }

        private string GetParagraphContent(Paragraph paragraph)
        {
            // Recopilar todos los runs con su texto y formato
            // También rastrear imágenes inline (Drawing) que aparezcan en los runs
            var runs = new List<(string Text, RunProperties? Props)>();
            var inlineImages = new Dictionary<int, string>(); // runIndex → imgHtml

            int runIndex = 0;
            foreach (var element in paragraph.Elements())
            {
                if (element is Run run)
                {
                    // Verificar si este run contiene una imagen Drawing
                    var drawingImg = ExtractDrawingFromRun(run);
                    if (!string.IsNullOrEmpty(drawingImg))
                    {
                        inlineImages[runIndex] = drawingImg;
                    }
                    runs.Add(ExtractRunData(run));
                    runIndex++;
                }
                else if (element is Hyperlink)
                {
                    foreach (var hRun in element.Elements<Run>())
                    {
                        var drawingImg = ExtractDrawingFromRun(hRun);
                        if (!string.IsNullOrEmpty(drawingImg))
                        {
                            inlineImages[runIndex] = drawingImg;
                        }
                        runs.Add(ExtractRunData(hRun));
                        runIndex++;
                    }
                }
            }

            if (runs.Count == 0) return "";

            // FUSIONAR runs consecutivos con formato equivalente
            runs = MergeConsecutiveRuns(runs, inlineImages);

            // Concatenar todo el texto plano para identificar marcadores de plantilla
            var plainTexts = runs.Select(r => r.Text).ToArray();
            var fullPlainText = string.Concat(plainTexts);

            // Identificar regiones de marcadores << ... >> y {{ ... }} en el texto combinado
            var markerRegions = FindMarkerRegions(fullPlainText);

            // Construir HTML: aplicar formato solo fuera de marcadores
            var sb = new StringBuilder();
            int globalPos = 0;

            for (int ri = 0; ri < runs.Count; ri++)
            {
                var (text, props) = runs[ri];

                // Si este run tiene una imagen, emitirla
                if (inlineImages.TryGetValue(ri, out var imgHtml))
                {
                    sb.Append(imgHtml);
                }

                if (string.IsNullOrEmpty(text))
                    continue;

                // Para cada carácter del run, verificar si está dentro de un marcador
                var markerPart = new StringBuilder();
                var normalPart = new StringBuilder();

                for (int i = 0; i < text.Length; i++)
                {
                    bool inMarker = IsInMarkerRegion(globalPos, markerRegions);

                    if (inMarker)
                    {
                        // Si hay texto normal acumulado, emitirlo con formato
                        if (normalPart.Length > 0)
                        {
                            sb.Append(ApplyRunFormatting(
                                System.Net.WebUtility.HtmlEncode(normalPart.ToString()), props));
                            normalPart.Clear();
                        }
                        markerPart.Append(text[i]);
                    }
                    else
                    {
                        // Si hay texto de marcador acumulado, emitirlo SIN formato
                        if (markerPart.Length > 0)
                        {
                            sb.Append(System.Net.WebUtility.HtmlEncode(markerPart.ToString()));
                            markerPart.Clear();
                        }
                        normalPart.Append(text[i]);
                    }

                    globalPos++;
                }

                // Flush lo que quede
                if (markerPart.Length > 0)
                    sb.Append(System.Net.WebUtility.HtmlEncode(markerPart.ToString()));
                if (normalPart.Length > 0)
                    sb.Append(ApplyRunFormatting(
                        System.Net.WebUtility.HtmlEncode(normalPart.ToString()), props));
            }

            // Restaurar marcadores <<...>> y {{...}} que fueron HTML-encoded
            var result = sb.ToString();
            result = RestoreTemplateMarkers(result);
            return result;
        }

        /// <summary>
        /// Extrae texto plano y propiedades de formato de un Run.
        /// Retorna texto SIN encoding HTML y SIN formato aplicado.
        /// </summary>
        private (string Text, RunProperties? Props) ExtractRunData(Run run)
        {
            var text = new StringBuilder();
            foreach (var child in run.Elements())
            {
                if (child is Text t)
                {
                    text.Append(t.Text);
                }
                else if (child is Break)
                {
                    text.Append("\n"); // Usar placeholder, se convierte a <br/> en formato
                }
                else if (child is TabChar)
                {
                    text.Append("\t"); // Usar placeholder
                }
            }
            return (text.ToString(), run.RunProperties);
        }

        /// <summary>
        /// Encuentra las regiones (start, end) de marcadores de plantilla en el texto combinado.
        /// Busca << ... >> y {{ ... }}.
        /// </summary>
        private List<(int Start, int End)> FindMarkerRegions(string text)
        {
            var regions = new List<(int Start, int End)>();

            // Buscar << ... >>
            int pos = 0;
            while (pos < text.Length - 1)
            {
                int start = text.IndexOf("<<", pos, StringComparison.Ordinal);
                if (start == -1) break;
                int end = text.IndexOf(">>", start + 2, StringComparison.Ordinal);
                if (end == -1) break;
                regions.Add((start, end + 2)); // end + 2 para incluir los >>
                pos = end + 2;
            }

            // Buscar {{ ... }}
            pos = 0;
            while (pos < text.Length - 1)
            {
                int start = text.IndexOf("{{", pos, StringComparison.Ordinal);
                if (start == -1) break;
                int end = text.IndexOf("}}", start + 2, StringComparison.Ordinal);
                if (end == -1) break;
                regions.Add((start, end + 2));
                pos = end + 2;
            }

            return regions;
        }

        private bool IsInMarkerRegion(int pos, List<(int Start, int End)> regions)
        {
            foreach (var (start, end) in regions)
            {
                if (pos >= start && pos < end) return true;
            }
            return false;
        }

        /// <summary>
        /// Aplica formato HTML (bold, italic, etc.) a un fragmento de texto.
        /// </summary>
        private string ApplyRunFormatting(string htmlContent, RunProperties? rProps)
        {
            if (string.IsNullOrEmpty(htmlContent))
                return htmlContent;

            var content = htmlContent;

            // Reemplazar placeholders de break y tab (ya HTML-encoded por HtmlEncode no afecta \n \t)
            content = content.Replace("\n", "<br/>");
            content = content.Replace("\t", "&emsp;");

            if (rProps == null)
                return content;

            if (rProps.Bold != null)
                content = $"<strong>{content}</strong>";

            if (rProps.Italic != null)
                content = $"<em>{content}</em>";

            if (rProps.Underline?.Val?.Value != null &&
                rProps.Underline.Val.Value != UnderlineValues.None)
                content = $"<u>{content}</u>";

            if (rProps.Strike != null)
                content = $"<s>{content}</s>";

            // Font-size: solo aplicar si es significativamente diferente del base (9pt)
            var fontSize = rProps.FontSize?.Val?.Value;
            if (fontSize != null && int.TryParse(fontSize, out int halfPt))
            {
                var ptSize = halfPt / 2;
                // Solo aplicar si es significativamente diferente del base 8pt
                if (ptSize < 7 || ptSize > 9)
                {
                    content = $"<span style=\"font-size:{ptSize}pt\">{content}</span>";
                }
            }

            // Color: solo aplicar si no es negro ni auto (evitar redundancia)
            var color = rProps.Color?.Val?.Value;
            if (color != null && color != "auto" && color != "000000")
            {
                content = $"<span style=\"color:#{color}\">{content}</span>";
            }

            return content;
        }

        /// <summary>
        /// Fusiona runs consecutivos que tienen formato equivalente (mismo bold, italic, etc.)
        /// para evitar fragmentación HTML que causa solapamiento en wkhtmltopdf.
        /// Dos runs son "equivalentes" si generarían los mismos tags HTML.
        /// </summary>
        private List<(string Text, RunProperties? Props)> MergeConsecutiveRuns(
            List<(string Text, RunProperties? Props)> runs,
            Dictionary<int, string> inlineImages)
        {
            if (runs.Count <= 1) return runs;

            var merged = new List<(string Text, RunProperties? Props)>();
            var newImages = new Dictionary<int, string>();
            int mergedIndex = 0;

            var currentText = runs[0].Text;
            var currentProps = runs[0].Props;
            if (inlineImages.ContainsKey(0))
                newImages[0] = inlineImages[0];

            for (int i = 1; i < runs.Count; i++)
            {
                if (!inlineImages.ContainsKey(i) && AreRunPropsEquivalent(currentProps, runs[i].Props))
                {
                    // Fusionar: concatenar texto
                    currentText += runs[i].Text;
                }
                else
                {
                    // Emitir el run acumulado
                    merged.Add((currentText, currentProps));
                    mergedIndex++;

                    // Comenzar nuevo run
                    currentText = runs[i].Text;
                    currentProps = runs[i].Props;
                    if (inlineImages.ContainsKey(i))
                        newImages[mergedIndex] = inlineImages[i];
                }
            }

            // Emitir el último run
            merged.Add((currentText, currentProps));

            // Actualizar el diccionario de imágenes
            inlineImages.Clear();
            foreach (var kv in newImages)
                inlineImages[kv.Key] = kv.Value;

            return merged;
        }

        /// <summary>
        /// Compara si dos RunProperties generarían HTML equivalente.
        /// Ignora diferencias menores en font-size (8-10pt range → same base).
        /// </summary>
        private bool AreRunPropsEquivalent(RunProperties? a, RunProperties? b)
        {
            if (a == null && b == null) return true;
            if (a == null || b == null) return false;

            // Comparar bold
            bool aBold = a.Bold != null;
            bool bBold = b.Bold != null;
            if (aBold != bBold) return false;

            // Comparar italic
            bool aItalic = a.Italic != null;
            bool bItalic = b.Italic != null;
            if (aItalic != bItalic) return false;

            // Comparar underline
            bool aUnderline = a.Underline?.Val?.Value != null && a.Underline.Val.Value != UnderlineValues.None;
            bool bUnderline = b.Underline?.Val?.Value != null && b.Underline.Val.Value != UnderlineValues.None;
            if (aUnderline != bUnderline) return false;

            // Comparar font-size: solo considerar diferente si una genera span y la otra no
            int aSize = 0, bSize = 0;
            if (a.FontSize?.Val?.Value != null) int.TryParse(a.FontSize.Val.Value, out aSize);
            if (b.FontSize?.Val?.Value != null) int.TryParse(b.FontSize.Val.Value, out bSize);
            aSize = aSize > 0 ? aSize / 2 : 8;
            bSize = bSize > 0 ? bSize / 2 : 8;
            // Solo generamos span si <7 o >9, son equivalentes si ambos están en 7-9 range
            bool aGeneratesSpan = aSize < 7 || aSize > 9;
            bool bGeneratesSpan = bSize < 7 || bSize > 9;
            if (aGeneratesSpan != bGeneratesSpan) return false;
            if (aGeneratesSpan && bGeneratesSpan && aSize != bSize) return false;

            // Comparar color: ignorar negro/auto
            var aColor = a.Color?.Val?.Value;
            var bColor = b.Color?.Val?.Value;
            bool aHasColor = aColor != null && aColor != "auto" && aColor != "000000";
            bool bHasColor = bColor != null && bColor != "auto" && bColor != "000000";
            if (aHasColor != bHasColor) return false;
            if (aHasColor && bHasColor && aColor != bColor) return false;

            return true;
        }

        /// <summary>
        /// Fusiona tags HTML consecutivos iguales para evitar que wkhtmltopdf
        /// colapse los espacios entre ellos. Por ejemplo:
        ///   <strong>MANUAL </strong><strong>DE </strong><strong>PUESTOS</strong>
        /// se convierte en:
        ///   <strong>MANUAL DE PUESTOS</strong>
        /// </summary>
        private string MergeConsecutiveTags(string html)
        {
            var result = html;
            string previous;

            // Fusionar <strong>...</strong><strong>...</strong>
            do
            {
                previous = result;
                result = Regex.Replace(result, @"</strong>\s*<strong>", "", RegexOptions.IgnoreCase);
            } while (result != previous);

            // Fusionar <em>...</em><em>...</em>
            do
            {
                previous = result;
                result = Regex.Replace(result, @"</em>\s*<em>", "", RegexOptions.IgnoreCase);
            } while (result != previous);

            // Fusionar <u>...</u><u>...</u>
            do
            {
                previous = result;
                result = Regex.Replace(result, @"</u>\s*<u>", "", RegexOptions.IgnoreCase);
            } while (result != previous);

            // Fusionar <span style="X">...</span><span style="X">...</span> (mismo estilo)
            do
            {
                previous = result;
                result = Regex.Replace(result,
                    @"</span>\s*<span style=""([^""]+)"">",
                    m => {
                        // Solo fusionar si el span anterior tiene el mismo estilo
                        // Buscar el span de apertura anterior
                        return "";
                    },
                    RegexOptions.IgnoreCase);

                // Approach más simple: fusionar spans con el mismo estilo exacto
                result = Regex.Replace(result,
                    @"(<span style=""([^""]+)"">)(.*?)</span>\s*<span style=""\2"">(.*?)</span>",
                    "$1$3$4</span>",
                    RegexOptions.Singleline);
            } while (result != previous);

            return result;
        }

        private string RestoreTemplateMarkers(string htmlEncoded)
        {
            // Los marcadores se encodean por HtmlEncode.
            // Restaurar << >> {{ }} para que el parser de plantillas los encuentre.
            var result = htmlEncoded;

            result = result.Replace("&lt;&lt;", "<<");
            result = result.Replace("&gt;&gt;", ">>");

            // {{ y }} no se encodean por HtmlEncode (solo < > & " se encodean)
            // Pero por si acaso, también restaurar los corchetes
            result = result.Replace("&#123;&#123;", "{{");
            result = result.Replace("&#125;&#125;", "}}");

            return result;
        }

        private bool ContainsTemplateMarkers(string? content)
        {
            if (content == null) return false;
            return content.Contains("<<") || content.Contains("{{");
        }

        private string GetParagraphAlignment(Paragraph paragraph)
        {
            var jc = paragraph.ParagraphProperties?.Justification;
            if (jc?.Val?.Value == null) return "";

            if (jc.Val.Value == JustificationValues.Center) return "center";
            if (jc.Val.Value == JustificationValues.Right) return "right";
            // No usar justify - causa solapamiento de texto en celdas estrechas con wkhtmltopdf
            if (jc.Val.Value == JustificationValues.Both) return "left";
            return "";
        }

        private string GetTableStyle(Table table)
        {
            var styles = new List<string>
            {
                "border-collapse:collapse",
                "width:100%"
            };

            var tblProps = table.GetFirstChild<TableProperties>();
            var borders = tblProps?.TableBorders;
            if (borders != null)
            {
                if (HasVisibleBorder(borders.TopBorder))
                    styles.Add("border-top:1px solid #000");
                if (HasVisibleBorder(borders.BottomBorder))
                    styles.Add("border-bottom:1px solid #000");
                if (HasVisibleBorder(borders.LeftBorder))
                    styles.Add("border-left:1px solid #000");
                if (HasVisibleBorder(borders.RightBorder))
                    styles.Add("border-right:1px solid #000");
            }

            return $" style=\"{string.Join(";", styles)}\"";
        }

        private string GetRowStyle(TableRow row)
        {
            var rowProps = row.TableRowProperties;
            if (rowProps == null) return "";

            var styles = new List<string>();
            var height = rowProps.GetFirstChild<TableRowHeight>();
            if (height?.Val?.Value != null)
            {
                var px = TwipsToPx((int)height.Val.Value);
                styles.Add($"height:{px}px");
            }

            return styles.Count > 0 ? $" style=\"{string.Join(";", styles)}\"" : "";
        }

        private void AppendBorderStyle(List<string> styles, BorderType? border, string side)
        {
            if (border == null) return;

            var val = border.Val?.Value;
            if (val == null || val == BorderValues.None || val == BorderValues.Nil)
                return;

            var color = border.Color?.Value ?? "000000";
            if (color == "auto") color = "000000";

            var size = border.Size?.Value ?? 4;
            var px = Math.Max(1, (int)(size / 8));

            string lineStyle = "solid";
            if (val == BorderValues.Double) lineStyle = "double";
            else if (val == BorderValues.Dotted) lineStyle = "dotted";
            else if (val == BorderValues.Dashed) lineStyle = "dashed";

            styles.Add($"border-{side}:{px}px {lineStyle} #{color}");
        }

        private bool HasVisibleBorder(BorderType? border)
        {
            if (border?.Val?.Value == null) return false;
            return border.Val.Value != BorderValues.None && border.Val.Value != BorderValues.Nil;
        }

        private static int TwipsToPx(int twips)
        {
            // 1 twip = 1/1440 pulgada, 1 pulgada = 96px → 1 twip ≈ 96/1440
            return (int)Math.Round(twips * 96.0 / 1440.0);
        }

        /// <summary>
        /// Post-procesa el HTML para aplicar rowspan en celdas con data-vmerge.
        /// </summary>
        public string ApplyVerticalMerge(string html)
        {
            // Proceso simplificado: buscar celdas con data-vmerge="restart" y contar
            // cuántas "continue" le siguen en la misma posición de columna.
            // Para una primera versión funcional, eliminar las celdas "continue"
            // y añadir rowspan a las "restart".

            var result = html;

            // Eliminar celdas que son continuación de merge vertical
            result = Regex.Replace(result,
                @"<td[^>]*data-vmerge=""continue""[^>]*>.*?</td>",
                "",
                RegexOptions.Singleline);

            // Limpiar atributos data-vmerge restantes
            result = Regex.Replace(result, @"\s*data-vmerge=""restart""", "");

            return result;
        }

        private string GetBaseStyles()
        {
            return @"
                @media print {
                    body { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
                    table { page-break-inside: auto; }
                    tr { page-break-inside: avoid; page-break-after: auto; }
                }
                * { margin: 0; padding: 0; box-sizing: border-box; }
                body {
                    font-family: 'Segoe UI', 'Calibri', 'Verdana', 'Arial', sans-serif;
                    font-size: 8pt;
                    line-height: 1.4;
                    color: #000;
                    word-spacing: 1.5px;
                    letter-spacing: 0.3px;
                    -webkit-font-smoothing: antialiased;
                    text-rendering: optimizeLegibility;
                }
                .document {
                    max-width: 100%;
                    padding: 0;
                }
                table {
                    border-collapse: collapse;
                    width: 100%;
                    page-break-inside: auto;
                    margin-bottom: 3px;
                    table-layout: auto;
                    word-spacing: 1.5px;
                    letter-spacing: 0.3px;
                }
                tr { page-break-inside: avoid; }
                td {
                    padding: 4px 6px;
                    border: 1px solid #000;
                    vertical-align: top;
                    font-size: 8pt;
                    line-height: 1.4;
                    word-wrap: break-word;
                    overflow-wrap: break-word;
                    word-spacing: 1.5px;
                    letter-spacing: 0.3px;
                }
                p {
                    margin: 2px 0;
                    line-height: 1.4;
                    word-spacing: 1.5px;
                    letter-spacing: 0.3px;
                }
                div {
                    margin: 0;
                    word-spacing: 1.5px;
                    letter-spacing: 0.3px;
                }
                strong {
                    font-weight: bold;
                    letter-spacing: 0.4px;
                }
                u { text-decoration: underline; }
                /* Header y footer del documento */
                .doc-header {
                    margin-bottom: 6px;
                    padding-bottom: 3px;
                }
                .doc-header table {
                    table-layout: fixed;
                }
                .doc-header img {
                    max-width: 100%;
                    height: auto;
                    display: block;
                    margin: 0 auto;
                }
                .doc-footer {
                    text-align: center;
                    margin-top: 8px;
                    padding-top: 4px;
                    border-top: 1px solid #ccc;
                    font-size: 7pt;
                }
            ";
        }
    }
}
