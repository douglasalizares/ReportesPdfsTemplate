using Reportes.Mre.Pdfs;
using Reportes.Mre.Pdfs.TestConsole;

Console.WriteLine("╔══════════════════════════════════════════════════════════╗");
Console.WriteLine("║   REPORTES.MRE.PDFS — Prueba de Generacion PDF         ║");
Console.WriteLine("╚══════════════════════════════════════════════════════════╝");
Console.WriteLine();

// ─────────────────────────────────────────────────────────────
// PASO 1: Construir el dataSource con datos random realistas
// ─────────────────────────────────────────────────────────────

var dataSource = new ForrmatoPoaiDto
{
    // ═══════════════════════════════════════════
    // I. UNIDAD ORGANIZACIONAL
    // ═══════════════════════════════════════════
    Ubicacion = "SERVICIO CENTRAL",
    LocalizacionGeografica = "La Paz - Zona Central, Calle Ingavi Nro. 1075",
    NivelSuperior = "Viceministerio de Gestión Institucional",
    NivelOperativo = "Dirección General de Asuntos Administrativos",
    NivelJerarquico = "Profesional IV - Nivel Operativo",

    // ═══════════════════════════════════════════
    // II. IDENTIFICACIÓN DEL PUESTO
    // ═══════════════════════════════════════════
    DenominacionPuesto = "Profesional en Gestión de Recursos Humanos",
    NombreCargo = "Jefe de Unidad de Administración de Personal",
    CategoriaPuesto = "Superior",
    NroItem = "ADM-2024-0847",
    Dependencia = "Dirección General de Asuntos Administrativos",
    BajoSupervicion = "Director General de Asuntos Administrativos - Supervisa las actividades operativas y estratégicas de la unidad",

    // Relaciones Intrainstitucionales (5 items)
    RelacionesIntrainstitucionales = new List<CodificadorDTO>
    {
        new() { Id = 1, Nombre = "Dirección General de Asuntos Jurídicos", Activa = true },
        new() { Id = 2, Nombre = "Dirección General de Planificación", Activa = true },
        new() { Id = 3, Nombre = "Unidad Financiera", Activa = true },
        new() { Id = 4, Nombre = "Dirección de Tecnologías de Información", Activa = true },
        new() { Id = 5, Nombre = "Unidad de Auditoría Interna", Activa = true },
    },

    // Relaciones Interinstitucionales (4 items)
    RelacionesInterinstitucionales = new List<CodificadorDTO>
    {
        new() { Id = 1, Nombre = "Ministerio de Economía y Finanzas Públicas" },
        new() { Id = 2, Nombre = "Contraloría General del Estado" },
        new() { Id = 3, Nombre = "Servicio Nacional de Patrimonio del Estado (SENAPE)" },
        new() { Id = 4, Nombre = "Autoridad de Fiscalización y Control Social de Empresas" },
    },

    // ═══════════════════════════════════════════
    // OBJETIVO DEL PUESTO
    // ═══════════════════════════════════════════
    ObjetivoPuesto = "Planificar, organizar, dirigir y controlar los procesos de administración de personal, " +
                     "dotación, evaluación del desempeño, movilidad funcionaria y retiro, conforme a la Ley 2027 " +
                     "del Estatuto del Funcionario Público y las Normas Básicas del Sistema de Administración de Personal (NB-SAP), " +
                     "garantizando la eficiencia y transparencia en la gestión de recursos humanos de la institución.",

    // ═══════════════════════════════════════════
    // FUNCIONES DEL PUESTO (6 funciones con porcentajes)
    // ═══════════════════════════════════════════
    FuncionesPuesto = new List<FuncionPuestoDto>
    {
        new()
        {
            Numero = 1,
            Funcion = "Elaborar, revisar y aprobar planillas de sueldos y beneficios del personal permanente y eventual",
            FuncionPuestoPorcentaje = 20,
            Resultado = "Planillas mensuales elaboradas, revisadas y aprobadas sin observaciones dentro de los 5 primeros días hábiles de cada mes"
        },
        new()
        {
            Numero = 2,
            Funcion = "Administrar el sistema integrado de control de asistencia y gestionar los reportes de puntualidad y permanencia",
            FuncionPuestoPorcentaje = 15,
            Resultado = "Reportes mensuales de asistencia generados y socializados con las áreas correspondientes"
        },
        new()
        {
            Numero = 3,
            Funcion = "Coordinar y ejecutar los procesos de reclutamiento, selección e incorporación de personal conforme a la normativa vigente",
            FuncionPuestoPorcentaje = 20,
            Resultado = "Procesos de dotación de personal ejecutados cumpliendo plazos y normativa, con informes de selección documentados"
        },
        new()
        {
            Numero = 4,
            Funcion = "Diseñar e implementar programas de capacitación y desarrollo profesional para los servidores públicos de la entidad",
            FuncionPuestoPorcentaje = 15,
            Resultado = "Plan anual de capacitación ejecutado al 90%, con evaluaciones de impacto realizadas"
        },
        new()
        {
            Numero = 5,
            Funcion = "Gestionar los procesos de evaluación del desempeño del personal, elaborar informes y proponer mejoras organizacionales",
            FuncionPuestoPorcentaje = 15,
            Resultado = "Evaluaciones semestrales completadas para el 100% del personal, con planes de mejora individuales establecidos"
        },
        new()
        {
            Numero = 6,
            Funcion = "Atender consultas, reclamos y solicitudes del personal relacionadas con beneficios sociales, vacaciones y certificaciones laborales",
            FuncionPuestoPorcentaje = 15,
            Resultado = "Solicitudes atendidas dentro de las 48 horas hábiles con satisfacción del usuario interno superior al 85%"
        },
    },

    // ═══════════════════════════════════════════
    // III. FORMACIÓN ACADÉMICA
    // ═══════════════════════════════════════════
    GradoFormacion = new List<string>
    {
        "Licenciatura en Administración de Empresas",
        "Licenciatura en Derecho",
        "Licenciatura en Ingeniería Comercial",
        "Licenciatura en Psicología Organizacional",
        "Licenciatura en Ciencias de la Educación"
    },

    FormacionAdicional = new List<PosgradoDto>
    {
        new()
        {
            Grado = new CodificadorDTO { Id = 1, Nombre = "Diplomado" },
            Descripcion = "Gestión Pública y Control Gubernamental"
        },
        new()
        {
            Grado = new CodificadorDTO { Id = 2, Nombre = "Diplomado" },
            Descripcion = "Derecho del Trabajo y Seguridad Social"
        },
        new()
        {
            Grado = new CodificadorDTO { Id = 3, Nombre = "Maestría" },
            Descripcion = "Administración de Empresas con mención en Recursos Humanos"
        },
        new()
        {
            Grado = new CodificadorDTO { Id = 4, Nombre = "Especialidad" },
            Descripcion = "Gestión del Talento Humano y Desarrollo Organizacional"
        },
    },

    // ═══════════════════════════════════════════
    // IV. EXPERIENCIA LABORAL
    // ═══════════════════════════════════════════
    ExperienciaLaboralGeneral = "5 años o más",
    ExperienciaLaboralGeneralF = "Experiencia general en administración pública o privada en cargos de responsabilidad",
    ExperienciaLaboralEspecifica = "3 años o más",
    ExperienciaLaboralEspecificaF = "Experiencia específica en gestión de recursos humanos, administración de personal o desarrollo organizacional",
    NivelExperiencia = "Avanzado",
    OtrosConocimientos = "Manejo avanzado de los sistemas SIGMA y SIGEP. " +
                         "Conocimiento profundo de la Ley 2027 (Estatuto del Funcionario Público), " +
                         "Decreto Supremo 26115 (NB-SAP), Ley General del Trabajo y normativa conexa. " +
                         "Dominio de Microsoft Office (Excel avanzado, Word, PowerPoint). " +
                         "Conocimientos en gestión por competencias y evaluación del desempeño.",
    NormativaEspecifica = "Ley 2027 (Estatuto del Funcionario Público), " +
                          "D.S. 26115 (NB-SAP), " +
                          "Ley General del Trabajo, " +
                          "D.S. 23318-A (Responsabilidad por la Función Pública), " +
                          "Resoluciones del Ministerio de Trabajo",

    // ═══════════════════════════════════════════
    // IDIOMAS
    // ═══════════════════════════════════════════
    Idiomas = new IdiomasDto
    {
        Extranjero = new List<IdiomaCodificadorDTO>
        {
            new()
            {
                Idioma = new CodificadorDTO { Id = 1, Nombre = "Inglés" },
                Nivel = new CodificadorDTO { Id = 1, Nombre = "Intermedio (B1)" }
            },
            new()
            {
                Idioma = new CodificadorDTO { Id = 2, Nombre = "Portugués" },
                Nivel = new CodificadorDTO { Id = 2, Nombre = "Básico (A2)" }
            },
        },
        Originario = new List<IdiomaCodificadorDTO>
        {
            new()
            {
                Idioma = new CodificadorDTO { Id = 3, Nombre = "Aymara" },
                Nivel = new CodificadorDTO { Id = 3, Nombre = "Intermedio" }
            },
            new()
            {
                Idioma = new CodificadorDTO { Id = 4, Nombre = "Quechua" },
                Nivel = new CodificadorDTO { Id = 4, Nombre = "Básico" }
            },
        }
    },

    // ═══════════════════════════════════════════
    // V. COMPETENCIAS (5 competencias)
    // ═══════════════════════════════════════════
    Compentencias = new List<CompetenciaDto>
    {
        new()
        {
            Competencia = new CodificadorDTO { Id = 1, Nombre = "Liderazgo" },
            Grado = "Alto",
            Descripcion = "Capacidad de dirigir, motivar y orientar equipos de trabajo hacia el logro de objetivos institucionales"
        },
        new()
        {
            Competencia = new CodificadorDTO { Id = 2, Nombre = "Comunicación Efectiva" },
            Grado = "Alto",
            Descripcion = "Habilidad para transmitir información de manera clara, precisa y oportuna tanto oral como escrita"
        },
        new()
        {
            Competencia = new CodificadorDTO { Id = 3, Nombre = "Trabajo en Equipo" },
            Grado = "Alto",
            Descripcion = "Colaboración activa con diferentes áreas y niveles jerárquicos para alcanzar metas comunes"
        },
        new()
        {
            Competencia = new CodificadorDTO { Id = 4, Nombre = "Orientación a Resultados" },
            Grado = "Alto",
            Descripcion = "Enfoque permanente en la consecución de resultados con eficiencia, eficacia y calidad"
        },
        new()
        {
            Competencia = new CodificadorDTO { Id = 5, Nombre = "Pensamiento Analítico" },
            Grado = "Medio",
            Descripcion = "Capacidad de analizar información compleja, identificar patrones y proponer soluciones basadas en evidencia"
        },
    }
};

// ─────────────────────────────────────────────────────────────
// PASO 2: Generar el PDF (contrato idéntico a Aspose)
// ─────────────────────────────────────────────────────────────

var docxPath = Path.Combine(AppContext.BaseDirectory, "Recursos", "FORMATOFORMULARIO2024.docx");
var outputDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "PruebaPoaiPdf");
Directory.CreateDirectory(outputDir);
var outputPath = Path.Combine(outputDir, "POAI_TEST_OUTPUT.pdf");

Console.WriteLine($"  Plantilla DOCX : {docxPath}");
Console.WriteLine($"  Salida PDF     : {outputPath}");
Console.WriteLine($"  Archivo existe : {File.Exists(docxPath)}");
Console.WriteLine();

try
{
    Console.Write("[1/3] Leyendo plantilla DOCX...");
    var doc = new Document(docxPath);
    Console.WriteLine(" OK");

    Console.Write("[2/3] Procesando datos con ReportingEngine...");
    var engine = new ReportingEngine();
    engine.BuildReport(doc, dataSource, "data");
    Console.WriteLine(" OK");

    Console.Write("[3/3] Generando PDF...");
    doc.Save(outputPath);
    Console.WriteLine(" OK");

    Console.WriteLine();
    Console.WriteLine("════════════════════════════════════════════════════════");
    Console.WriteLine($"  PDF GENERADO EXITOSAMENTE");
    Console.WriteLine($"  Ruta: {outputPath}");

    if (File.Exists(outputPath))
    {
        var fileInfo = new FileInfo(outputPath);
        Console.WriteLine($"  Tamanio: {fileInfo.Length / 1024.0:F1} KB");
    }

    Console.WriteLine("════════════════════════════════════════════════════════");

    // Resumen de datos utilizados
    Console.WriteLine();
    Console.WriteLine("--- RESUMEN DE DATOS INYECTADOS ---");
    Console.WriteLine($"  Campos simples:              17 campos");
    Console.WriteLine($"  Relaciones Intrainstitucional: {dataSource.RelacionesIntrainstitucionales.Count} items");
    Console.WriteLine($"  Relaciones Interinstitucional: {dataSource.RelacionesInterinstitucionales.Count} items");
    Console.WriteLine($"  Funciones del Puesto:          {dataSource.FuncionesPuesto.Count} funciones");
    Console.WriteLine($"  Grados de Formacion:           {dataSource.GradoFormacion.Count} grados");
    Console.WriteLine($"  Formacion Adicional:           {dataSource.FormacionAdicional.Count} posgrados");
    Console.WriteLine($"  Idiomas Extranjeros:           {dataSource.Idiomas.Extranjero?.Count ?? 0} idiomas");
    Console.WriteLine($"  Idiomas Originarios:           {dataSource.Idiomas.Originario?.Count ?? 0} idiomas");
    Console.WriteLine($"  Competencias:                  {dataSource.Compentencias.Count} competencias");
    Console.WriteLine($"  TOTAL items en listas:         {dataSource.RelacionesIntrainstitucionales.Count + dataSource.RelacionesInterinstitucionales.Count + dataSource.FuncionesPuesto.Count + dataSource.GradoFormacion.Count + dataSource.FormacionAdicional.Count + (dataSource.Idiomas.Extranjero?.Count ?? 0) + (dataSource.Idiomas.Originario?.Count ?? 0) + dataSource.Compentencias.Count} items");
}
catch (FileNotFoundException ex)
{
    Console.WriteLine($" ERROR");
    Console.WriteLine();
    Console.WriteLine($"  No se encontro el archivo: {ex.FileName}");
    Console.WriteLine($"  Verifique que la plantilla DOCX exista en la ruta indicada.");
}
catch (DllNotFoundException ex)
{
    Console.WriteLine($" ERROR");
    Console.WriteLine();
    Console.WriteLine($"  DLL nativa no encontrada: {ex.Message}");
    Console.WriteLine();
    Console.WriteLine("  SOLUCION: Descargue libwkhtmltox.dll (x64) y coloquela en:");
    Console.WriteLine($"    {Path.Combine(AppContext.BaseDirectory, "libwkhtmltox.dll")}");
    Console.WriteLine("  Descarga: https://github.com/rdvojmoc/DinkToPdf/tree/master/v0.12.4/64%20bit");
}
catch (Exception ex)
{
    Console.WriteLine($" ERROR");
    Console.WriteLine();
    Console.WriteLine($"  Tipo:    {ex.GetType().Name}");
    Console.WriteLine($"  Mensaje: {ex.Message}");
    if (ex.InnerException != null)
        Console.WriteLine($"  Inner:   {ex.InnerException.Message}");
    Console.WriteLine();
    Console.WriteLine("  Stack Trace:");
    Console.WriteLine($"  {ex.StackTrace}");
}

// ═══════════════════════════════════════════════════════════
// PRUEBA 2: Plantilla ZIP (HTML)
// ═══════════════════════════════════════════════════════════
Console.WriteLine();
Console.WriteLine("════════════════════════════════════════════════════════");
Console.WriteLine("  PRUEBA 2: Plantilla ZIP (HTML)");
Console.WriteLine("════════════════════════════════════════════════════════");

var zipPath = Path.Combine(AppContext.BaseDirectory, "Recursos", "Plantilla.zip");
var outputPathZip = Path.Combine(outputDir, "POAI_TEST_ZIP_OUTPUT.pdf");

Console.WriteLine($"  Plantilla ZIP : {zipPath}");
Console.WriteLine($"  Archivo existe: {File.Exists(zipPath)}");

if (File.Exists(zipPath))
{
    try
    {
        Console.Write("[1/3] Leyendo plantilla ZIP...");
        var docZip = new Document(zipPath);
        Console.WriteLine(" OK");

        Console.Write("[2/3] Procesando datos con ReportingEngine...");
        var engineZip = new ReportingEngine();
        engineZip.BuildReport(docZip, dataSource, "data");
        Console.WriteLine(" OK");

        Console.Write("[3/3] Generando PDF...");
        docZip.Save(outputPathZip);
        Console.WriteLine(" OK");

        if (File.Exists(outputPathZip))
        {
            var fi = new FileInfo(outputPathZip);
            Console.WriteLine($"\n  PDF ZIP generado: {outputPathZip} ({fi.Length / 1024.0:F1} KB)");
        }
    }
    catch (Exception ex)
    {
        Console.WriteLine($" ERROR: {ex.Message}");
        if (ex.InnerException != null)
            Console.WriteLine($"  Inner: {ex.InnerException.Message}");
        Console.WriteLine($"  Stack: {ex.StackTrace}");
    }
}
else
{
    Console.WriteLine("  [SKIP] Plantilla.zip no encontrada");
}

Console.WriteLine();
Console.WriteLine("Presione ENTER para salir...");
Console.ReadLine();
