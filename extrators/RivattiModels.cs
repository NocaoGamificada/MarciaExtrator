using System.Collections.Generic;

namespace MarciaExtrator.Models
{
    public class RivattiProduto
    {
        public string Nome { get; set; } = string.Empty;
        public string Especificacoes { get; set; } = string.Empty;
        public List<RivattiVariante> Variantes { get; set; } = new List<RivattiVariante>();
        public string Embalagem { get; set; } = string.Empty;
        public string Descricao { get; set; } = string.Empty;
        public string Preco { get; set; } = string.Empty;
        public string ImagemPath { get; set; } = string.Empty;
    }

    public class RivattiVariante
    {
        public string Codigo { get; set; } = string.Empty;
        public string Cor { get; set; } = string.Empty;
    }
}
