using System.Text.RegularExpressions;

namespace Reportes.Mre.Pdfs.Core
{
    /// <summary>
    /// Parsea la sintaxis de plantillas Aspose y la convierte a Scriban.
    /// Maneja la promoción de loops a nivel de fila de tabla.
    /// </summary>
    internal static class AsposeTemplateSyntaxParser
    {
        private static readonly Regex HtmlTagPattern =
            new(@"<[^>]+>", RegexOptions.Compiled);

        private static readonly Regex FieldPattern =
            new(@"<<\s*\[\s*(.+?)\s*\]\s*>>", RegexOptions.Compiled);

        private static readonly Regex ForeachOpenPattern =
            new(@"<<\s*foreach\s*\[\s*(.+?)\s+in\s+(.+?)\s*\]\s*>>", RegexOptions.Compiled);

        private static readonly Regex ForeachClosePattern =
            new(@"<<\s*/\s*foreach\s*>>", RegexOptions.Compiled);

        private static readonly Regex CellMergePattern =
            new(@"<<\s*cellMerge\s*>>", RegexOptions.Compiled);

        private static readonly Regex RestartNumPattern =
            new(@"<<\s*restartNum\s*>>", RegexOptions.Compiled);

        private static readonly Regex ForDirectivePattern =
            new(@"\{\{\s*for\s+(\w+)\s+in\s+([\w.]+)\s*\}\}", RegexOptions.Compiled);

        private static readonly Regex EndDirectivePattern =
            new(@"\{\{\s*end\s*\}\}", RegexOptions.Compiled);

        /// <summary>
        /// Limpia tags HTML dentro de marcadores << ... >> que OpenXML fragmentó.
        /// </summary>
        public static string CleanHtmlInsideMarkers(string html)
        {
            if (string.IsNullOrEmpty(html)) return html;

            return Regex.Replace(html, @"<<((?:(?!>>).)*?)>>", m =>
            {
                var cleaned = HtmlTagPattern.Replace(m.Groups[1].Value, "");
                cleaned = Regex.Replace(cleaned, @"\s+", " ").Trim();
                return $"<<{cleaned}>>";
            }, RegexOptions.Singleline);
        }

        /// <summary>
        /// Limpia tags HTML dentro de {{ ... }} de Scriban.
        /// </summary>
        public static string CleanHtmlInsideScribanExpressions(string html)
        {
            if (string.IsNullOrEmpty(html)) return html;

            return Regex.Replace(html, @"\{\{((?:(?!\}\}).)*?)\}\}", m =>
            {
                var cleaned = HtmlTagPattern.Replace(m.Groups[1].Value, "");
                cleaned = Regex.Replace(cleaned, @"\s+", " ").Trim();
                return $"{{{{ {cleaned} }}}}";
            }, RegexOptions.Singleline);
        }

        /// <summary>
        /// Pipeline completo: Aspose HTML → Scriban HTML con loops promovidos a nivel fila.
        /// </summary>
        public static string ConvertToScriban(string htmlWithAsposeMarkers)
        {
            if (string.IsNullOrEmpty(htmlWithAsposeMarkers))
                return htmlWithAsposeMarkers;

            // Paso 0a: Decodificar marcadores HTML-encoded (de plantillas ZIP)
            // &lt;&lt;[data.Campo]&gt;&gt; → <<[data.Campo]>>
            var result = htmlWithAsposeMarkers;
            result = result.Replace("&lt;&lt;", "<<");
            result = result.Replace("&gt;&gt;", ">>");

            // Paso 0b: Limpiar tags HTML dentro de marcadores (de plantillas DOCX)
            result = CleanHtmlInsideMarkers(result);

            // Convertir foreach open/close
            result = ForeachOpenPattern.Replace(result, m =>
            {
                var variable = m.Groups[1].Value.Trim();
                var collection = m.Groups[2].Value.Trim();
                // Limpiar espacios dentro de la colección (ej: "data. Relaciones" → "data.Relaciones")
                collection = Regex.Replace(collection, @"\s+", "");
                return $"{{{{ for {variable} in {collection} }}}}";
            });

            result = ForeachClosePattern.Replace(result, "{{ end }}");

            // Marcar cellMerge y restartNum
            result = CellMergePattern.Replace(result, "<!--CELL_MERGE-->");
            result = RestartNumPattern.Replace(result, "");

            // Convertir campos simples
            result = FieldPattern.Replace(result, m =>
            {
                var expression = m.Groups[1].Value.Trim();
                return $"{{{{ {expression} }}}}";
            });

            // Limpiar tags HTML residuales dentro de {{ ... }}
            result = CleanHtmlInsideScribanExpressions(result);

            // PASO CRÍTICO: Promover loops row-level fuera de <tr>
            result = PromoteRowLevelLoops(result);

            return result;
        }

        /// <summary>
        /// Promueve los {{ for }} / {{ end }} que deben expandir FILAS DE TABLA completas.
        ///
        /// En Aspose, <<foreach>> dentro de una fila de tabla SIEMPRE duplica la fila entera.
        /// En HTML/Scriban, debemos mover {{ for }} ANTES de &lt;tr&gt; y {{ end }} DESPUÉS de &lt;/tr&gt;
        /// para lograr el mismo efecto.
        ///
        /// Regla: si {{ for }} está en una celda pero hay referencias a la variable del loop
        /// en OTRAS celdas de la misma fila, o {{ end }} está en otra celda/fila → row-level.
        /// Si {{ for }} y {{ end }} y TODAS las refs están en la misma celda → cell-level (no tocar).
        /// </summary>
        public static string PromoteRowLevelLoops(string html)
        {
            if (string.IsNullOrEmpty(html)) return html;

            var result = html;
            bool modified;

            do
            {
                modified = false;
                var match = ForDirectivePattern.Match(result);

                while (match.Success)
                {
                    int forPos = match.Index;
                    string forText = match.Value;
                    string loopVar = match.Groups[1].Value;

                    // ¿Está dentro de un <td>?
                    var forTd = FindContainingElement(result, forPos, "td");
                    if (forTd.Start == -1)
                    {
                        match = match.NextMatch();
                        continue;
                    }

                    // Encontrar el {{ end }} correspondiente
                    int endPos = FindMatchingEnd(result, forPos + forText.Length);
                    if (endPos == -1)
                    {
                        match = match.NextMatch();
                        continue;
                    }

                    var endMatch = EndDirectivePattern.Match(result, endPos);
                    string endText = endMatch.Value;

                    // ¿Está {{ end }} en el mismo <td>?
                    bool endInSameTd = endPos >= forTd.Start && (endPos + endText.Length) <= forTd.End;

                    bool needsPromotion = false;

                    if (!endInSameTd)
                    {
                        needsPromotion = true;
                    }
                    else
                    {
                        // Verificar si hay refs a loopVar en OTRAS celdas del mismo <tr>
                        var forTr = FindContainingElement(result, forPos, "tr");
                        if (forTr.Start != -1)
                        {
                            string trHtml = result.Substring(forTr.Start, forTr.End - forTr.Start);
                            string tdHtml = result.Substring(forTd.Start, forTd.End - forTd.Start);
                            string otherContent = trHtml.Replace(tdHtml, "");

                            if (Regex.IsMatch(otherContent, @"\{\{.*?" + Regex.Escape(loopVar) + @"\."))
                            {
                                needsPromotion = true;
                            }
                        }
                    }

                    if (!needsPromotion)
                    {
                        match = match.NextMatch();
                        continue;
                    }

                    // === PROMOVER: mover {{ for }} antes del <tr> y {{ end }} después de </tr> ===

                    // Encontrar el <tr> que contiene {{ for }}
                    var forTr2 = FindContainingElement(result, forPos, "tr");
                    if (forTr2.Start == -1) { match = match.NextMatch(); continue; }

                    // Encontrar el <tr> que contiene {{ end }}
                    var endTr = FindContainingElement(result, endPos, "tr");
                    if (endTr.Start == -1) { match = match.NextMatch(); continue; }

                    // Extraer las secciones del HTML
                    string before = result.Substring(0, forTr2.Start);
                    string middle = result.Substring(forTr2.Start, endTr.End - forTr2.Start);
                    string after = result.Substring(endTr.End);

                    // Remover {{ for ... }} del middle
                    int forInMiddle = forPos - forTr2.Start;
                    middle = middle.Remove(forInMiddle, forText.Length);

                    // Recalcular posición de {{ end }} después de remover {{ for }}
                    int endInMiddle = endPos - forTr2.Start;
                    if (endPos > forPos) endInMiddle -= forText.Length;
                    middle = middle.Remove(endInMiddle, endText.Length);

                    // Limpiar <div> vacíos que quedaron
                    middle = Regex.Replace(middle, @"<div[^>]*>\s*</div>", "");

                    // Reconstruir: {{ for }} envuelve todo el bloque de filas
                    result = before + forText + "\n" + middle + "\n{{ end }}" + after;
                    modified = true;
                    break; // Reiniciar búsqueda (los índices cambiaron)
                }
            } while (modified);

            return result;
        }

        /// <summary>
        /// Post-procesa el HTML renderizado para limpiar cellMerge y restartNum.
        /// </summary>
        public static string ApplyCellMerge(string renderedHtml)
        {
            if (string.IsNullOrEmpty(renderedHtml))
                return renderedHtml;

            var result = renderedHtml;

            // Limpiar todos los marcadores CELL_MERGE y RESTART_NUM del HTML final
            result = result.Replace("<!--CELL_MERGE-->", "");
            result = result.Replace("<!--RESTART_NUM-->", "");

            // Limpiar <div> vacíos residuales
            result = Regex.Replace(result, @"<div[^>]*>\s*</div>", "");

            return result;
        }

        // ═══════════════════════════════════════════════════
        //  MÉTODOS AUXILIARES
        // ═══════════════════════════════════════════════════

        /// <summary>
        /// Encuentra el elemento HTML que contiene la posición dada.
        /// Retorna (Start, End) donde Start es inicio de la tag de apertura
        /// y End es el final de la tag de cierre (incluyendo la tag).
        /// </summary>
        private static (int Start, int End) FindContainingElement(string html, int pos, string tagName)
        {
            string openTag = $"<{tagName}";
            string closeTag = $"</{tagName}>";

            // Buscar hacia atrás el tag de apertura más cercano que no esté cerrado
            int searchFrom = pos;
            int openPos = -1;

            while (searchFrom >= 0)
            {
                openPos = html.LastIndexOf(openTag, searchFrom, StringComparison.OrdinalIgnoreCase);
                if (openPos == -1) return (-1, -1);

                // Verificar que no haya un cierre de este tag entre openPos y pos
                int closeBeforePos = html.IndexOf(closeTag, openPos, StringComparison.OrdinalIgnoreCase);
                if (closeBeforePos == -1 || closeBeforePos > pos)
                {
                    // Este es nuestro tag contenedor
                    break;
                }

                // El tag encontrado ya estaba cerrado, buscar más atrás
                searchFrom = openPos - 1;
                openPos = -1;
            }

            if (openPos == -1) return (-1, -1);

            // Buscar el cierre correspondiente (manejar anidamiento)
            int depth = 1;
            int searchPos = openPos + openTag.Length;

            while (depth > 0 && searchPos < html.Length)
            {
                int nextOpen = html.IndexOf(openTag, searchPos, StringComparison.OrdinalIgnoreCase);
                int nextClose = html.IndexOf(closeTag, searchPos, StringComparison.OrdinalIgnoreCase);

                if (nextClose == -1) return (-1, -1);

                if (nextOpen != -1 && nextOpen < nextClose)
                {
                    depth++;
                    searchPos = nextOpen + openTag.Length;
                }
                else
                {
                    depth--;
                    if (depth == 0)
                    {
                        return (openPos, nextClose + closeTag.Length);
                    }
                    searchPos = nextClose + closeTag.Length;
                }
            }

            return (-1, -1);
        }

        /// <summary>
        /// Encuentra el {{ end }} correspondiente a un {{ for }}, manejando anidamiento.
        /// </summary>
        private static int FindMatchingEnd(string html, int startPos)
        {
            int depth = 1;
            int pos = startPos;

            while (pos < html.Length && depth > 0)
            {
                var nextFor = ForDirectivePattern.Match(html, pos);
                var nextEnd = EndDirectivePattern.Match(html, pos);

                if (!nextEnd.Success) return -1;

                if (nextFor.Success && nextFor.Index < nextEnd.Index)
                {
                    depth++;
                    pos = nextFor.Index + nextFor.Length;
                }
                else
                {
                    depth--;
                    if (depth == 0) return nextEnd.Index;
                    pos = nextEnd.Index + nextEnd.Length;
                }
            }

            return -1;
        }
    }
}
