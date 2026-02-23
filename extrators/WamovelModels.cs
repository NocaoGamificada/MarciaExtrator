using System.Collections.Generic;

namespace MarciaExtrator.Models
{
    public class WamovelProduto
    {
        public string Nome { get; set; } = string.Empty;
        public string Medidas { get; set; } = string.Empty;
        public string Descricao { get; set; } = string.Empty;
        public string ImagemPath { get; set; } = string.Empty;
        public List<WamovelVariante> Variantes { get; set; } = new List<WamovelVariante>();
    }

    public class WamovelVariante
    {
        public string Tecido { get; set; } = string.Empty;
        public Dictionary<string, string> Precos { get; set; } = new Dictionary<string, string>();
    }
}
