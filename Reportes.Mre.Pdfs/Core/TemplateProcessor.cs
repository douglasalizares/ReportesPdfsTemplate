using System.Collections;
using System.Reflection;
using Scriban;
using Scriban.Runtime;

namespace Reportes.Mre.Pdfs.Core
{
    /// <summary>
    /// Procesa una plantilla HTML con sintaxis Scriban usando un dataSource dinámico.
    /// Transforma el objeto dataSource en un ScriptObject accesible desde la plantilla.
    /// </summary>
    internal class TemplateProcessor
    {
        /// <summary>
        /// Procesa la plantilla HTML (ya convertida a sintaxis Scriban) con los datos proporcionados.
        /// </summary>
        /// <param name="scribanHtmlTemplate">HTML con marcadores Scriban {{ ... }}</param>
        /// <param name="dataSource">Objeto con datos para rellenar la plantilla</param>
        /// <param name="dataSourceName">Nombre del datasource en la plantilla (ej: "data")</param>
        /// <returns>HTML con datos resueltos</returns>
        public string Process(string scribanHtmlTemplate, object dataSource, string dataSourceName)
        {
            if (string.IsNullOrEmpty(scribanHtmlTemplate))
                throw new ArgumentException("La plantilla HTML no puede estar vacía.", nameof(scribanHtmlTemplate));

            var template = Template.Parse(scribanHtmlTemplate);

            if (template.HasErrors)
            {
                var errors = string.Join(Environment.NewLine, template.Messages.Select(m => m.ToString()));
                throw new InvalidOperationException(
                    $"Error al parsear la plantilla Scriban:{Environment.NewLine}{errors}");
            }

            var scriptObject = new ScriptObject();
            var dataScriptObject = ConvertToScriptObject(dataSource);
            scriptObject.Add(dataSourceName, dataScriptObject);

            var context = new TemplateContext();
            context.PushGlobal(scriptObject);
            context.MemberRenamer = member => member.Name;

            var result = template.Render(context);
            return result;
        }

        /// <summary>
        /// Convierte un objeto .NET a un ScriptObject de Scriban,
        /// preservando nombres de propiedades originales (PascalCase).
        /// </summary>
        private object ConvertToScriptObject(object? obj)
        {
            if (obj == null)
                return "";

            var type = obj.GetType();

            // Tipos primitivos y strings: devolver directamente
            if (type.IsPrimitive || type == typeof(string) || type == typeof(decimal) ||
                type == typeof(DateTime) || type == typeof(Guid))
            {
                return obj;
            }

            // Listas/colecciones: convertir cada elemento
            if (obj is IEnumerable enumerable && type != typeof(string))
            {
                var list = new ScriptArray();
                foreach (var item in enumerable)
                {
                    list.Add(ConvertToScriptObject(item));
                }
                return list;
            }

            // Objetos complejos: crear ScriptObject con propiedades
            var scriptObj = new ScriptObject();
            var properties = type.GetProperties(BindingFlags.Public | BindingFlags.Instance);

            foreach (var prop in properties)
            {
                try
                {
                    var value = prop.GetValue(obj);
                    scriptObj.Add(prop.Name, ConvertToScriptObject(value));
                }
                catch
                {
                    // Si una propiedad lanza excepción al leerla, usar cadena vacía
                    scriptObj.Add(prop.Name, "");
                }
            }

            return scriptObj;
        }
    }
}
