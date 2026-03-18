namespace Reportes.Mre.Pdfs.TestConsole
{
    /// <summary>
    /// DTOs idénticos a los del proyecto real para la prueba.
    /// </summary>
    public class CodificadorDTO
    {
        public int Id { get; set; }
        public string? Nombre { get; set; }
        public string? Descripcion { get; set; }
        public bool? Activa { get; set; }
    }

    public class FuncionPuestoDto
    {
        public int Numero { get; set; }
        public string Funcion { get; set; } = "";
        public decimal FuncionPuestoPorcentaje { get; set; }
        public string? Resultado { get; set; }
    }

    public class PosgradoDto
    {
        public CodificadorDTO Grado { get; set; } = new();
        public string Descripcion { get; set; } = "";
    }

    public class CompetenciaDto
    {
        public CodificadorDTO Competencia { get; set; } = new();
        public string Grado { get; set; } = "";
        public string Descripcion { get; set; } = "";
    }

    public class IdiomaCodificadorDTO
    {
        public CodificadorDTO Idioma { get; set; } = new();
        public CodificadorDTO Nivel { get; set; } = new();

        public string ValorStr
        {
            get
            {
                string strIdioma = Idioma?.Nombre ?? "";
                string strNivel = Nivel?.Nombre ?? "";
                return $"{strIdioma} - {strNivel}";
            }
        }
    }

    public class IdiomasDto
    {
        public List<IdiomaCodificadorDTO>? Extranjero { get; set; }
        public List<IdiomaCodificadorDTO>? Originario { get; set; }
    }

    public class ForrmatoPoaiDto
    {
        // I. Unidad Organizacional
        public string Ubicacion { get; set; } = "";
        public string LocalizacionGeografica { get; set; } = "";
        public string NivelSuperior { get; set; } = "";
        public string NivelOperativo { get; set; } = "";
        public string NivelJerarquico { get; set; } = "";

        // II. Identificación del Puesto
        public string DenominacionPuesto { get; set; } = "";
        public string NombreCargo { get; set; } = "";
        public string CategoriaPuesto { get; set; } = "";
        public string NroItem { get; set; } = "";
        public string Dependencia { get; set; } = "";
        public string BajoSupervicion { get; set; } = "";

        // Relaciones
        public List<CodificadorDTO> RelacionesIntrainstitucionales { get; set; } = new();
        public List<CodificadorDTO> RelacionesInterinstitucionales { get; set; } = new();

        // Objetivo y Funciones
        public string ObjetivoPuesto { get; set; } = "";
        public List<FuncionPuestoDto> FuncionesPuesto { get; set; } = new();

        // III. Formación
        public List<string> GradoFormacion { get; set; } = new();
        public List<PosgradoDto> FormacionAdicional { get; set; } = new();

        // Experiencia
        public string ExperienciaLaboralGeneral { get; set; } = "";
        public string ExperienciaLaboralGeneralF { get; set; } = "";
        public string ExperienciaLaboralEspecifica { get; set; } = "";
        public string ExperienciaLaboralEspecificaF { get; set; } = "";
        public string NivelExperiencia { get; set; } = "";
        public string OtrosConocimientos { get; set; } = "";
        public string NormativaEspecifica { get; set; } = "";

        // Idiomas
        public IdiomasDto Idiomas { get; set; } = new();

        // V. Competencias
        public List<CompetenciaDto> Compentencias { get; set; } = new();
    }
}
