using System.Collections.Generic;

namespace MarciaExtrator.Models
{
    public class ArtesianProduto
    {
        public string Nome { get; set; } = string.Empty;
        public string Codigo { get; set; } = string.Empty;
        public string Dimensoes { get; set; } = string.Empty;
        public List<ArtesianVariante> Variantes { get; set; } = new List<ArtesianVariante>();
        public string ImagemPath { get; set; } = string.Empty;
        public string PrazoEntrega { get; set; } = string.Empty;
    }

    public class ArtesianVariante
    {
        public string Estrutura { get; set; } = string.Empty;
        public string Encosto { get; set; } = string.Empty;
        public string Assento { get; set; } = string.Empty;
        public string PrecoVarejo { get; set; } = string.Empty;
    }
}
