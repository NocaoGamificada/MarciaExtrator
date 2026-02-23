using System.Collections.Generic;

namespace MarciaExtrator.Models
{
    public class FratiniProduto
    {
        public string NomeComercial { get; set; } = string.Empty;
        public string Descricao { get; set; } = string.Empty;
        public string Selo { get; set; } = string.Empty;
        public string ImagemPath { get; set; } = string.Empty;

        public List<FratiniVariante> Variantes { get; set; } = new List<FratiniVariante>();
    }

    public class FratiniVariante
    {
        public string Cores { get; set; } = string.Empty;
        public string CodigoComercial { get; set; } = string.Empty;
        public string Preco30Dias { get; set; } = string.Empty;
        public string Preco45Dias { get; set; } = string.Empty;
        public string Preco60Dias { get; set; } = string.Empty;
    }
}
