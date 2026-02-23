using System.Collections.Generic;

namespace MarciaExtrator.Models
{
    public class JhoviniProduto
    {
        public string Categoria { get; set; } = string.Empty; // e.g., "Banqueta", "Buffets"
        public string Nome { get; set; } = string.Empty;
        public string Descricao { get; set; } = string.Empty;
        public string ImagemPath { get; set; } = string.Empty;
        public List<JhoviniVariante> Variantes { get; set; } = new List<JhoviniVariante>();
    }

    public class JhoviniVariante
    {
        public string Descricao { get; set; } = string.Empty;
        public string Medidas { get; set; } = string.Empty;
        public Dictionary<string, string> Precos { get; set; } = new Dictionary<string, string>();
    }
}
