using System.Collections.Generic;

namespace MarciaExtrator.Models
{
    public class UultisProduto
    {
        public string Nome { get; set; } = string.Empty;
        public string Categoria { get; set; } = string.Empty;
        public string Designer { get; set; } = string.Empty;
        public string ImagemPath { get; set; } = string.Empty;

        public List<UultisVariante> Variantes { get; set; } = new List<UultisVariante>();
    }

    public class UultisVariante
    {
        public string Dimensoes { get; set; } = string.Empty;
        public string Codigo { get; set; } = string.Empty;
        public string Acabamento { get; set; } = string.Empty;
        public Dictionary<string, string> Precos { get; set; } = new Dictionary<string, string>();
    }
}
