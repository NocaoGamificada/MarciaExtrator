using System.Collections.Generic;

namespace MarciaExtrator.Models
{
    public class SalvaProduto
    {
        public string Nome { get; set; } = string.Empty;
        public string Categoria { get; set; } = string.Empty;
        public string ImagemPath { get; set; } = string.Empty;
        public List<SalvaVariante> Variantes { get; set; } = new List<SalvaVariante>();
    }

    public class SalvaVariante
    {
        public string Descricao { get; set; } = string.Empty;
        public string Medida { get; set; } = string.Empty;
        public Dictionary<string, string> Precos { get; set; } = new Dictionary<string, string>();
    }
}
