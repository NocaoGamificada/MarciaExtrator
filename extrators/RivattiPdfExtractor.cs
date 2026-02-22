using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using MarciaExtrator.Models;

namespace MarciaExtrator.Extrators
{
    public class RivattiPdfExtractor
    {
        public List<RivattiProduto> ExtrairProdutos(string pdfPath, string imagensDir)
        {
            var produtos = new List<RivattiProduto>();

            if (!Directory.Exists(imagensDir))
            {
                Directory.CreateDirectory(imagensDir);
            }

            using (var document = PdfDocument.Open(pdfPath))
            {
                foreach (var page in document.GetPages())
                {
                    var pageProdutos = ProcessPage(page, imagensDir);
                    produtos.AddRange(pageProdutos);
                }
            }

            return produtos;
        }

        private List<RivattiProduto> ProcessPage(Page page, string imagensDir)
        {
            var produtos = new List<RivattiProduto>();

            // Get all words, ignoring headers and footers
            var words = page.GetWords().Where(w => w.BoundingBox.Bottom < 770 && w.BoundingBox.Bottom > 50).ToList();
            if (!words.Any()) return produtos;

            // Find all 'Preço' entries. Assuming 'R$' indicates a price row block.
            var precoWords = words.Where(w => w.BoundingBox.Left >= 480 && w.Text == "R$")
                                  .OrderByDescending(w => w.BoundingBox.Bottom)
                                  .ToList();

            if (!precoWords.Any()) return produtos;

            // Get images and filter product photos vs ribbons/watermarks
            // Chairs usually have X > 40 and X < 80, and W/H > 20
            var pageImages = page.GetImages()
                .Where(i => i.Bounds.Left >= 40 && i.Bounds.Left <= 85 && i.Bounds.Width >= 20 && i.Bounds.Height >= 20)
                .ToList();

            // Determine boundaries based on midway distances between Preço lines
            var boundaries = new List<(double Top, double Bottom, double PrecoY)>();
            for (int i = 0; i < precoWords.Count; i++)
            {
                double precoY = precoWords[i].BoundingBox.Bottom;
                double top = i == 0 ? 770 : (precoWords[i - 1].BoundingBox.Bottom + precoY) / 2;
                double bottom = i == precoWords.Count - 1 ? 50 : (precoY + precoWords[i + 1].BoundingBox.Bottom) / 2;

                boundaries.Add((top, bottom, precoY));
            }

            foreach (var b in boundaries)
            {
                var prodWords = words.Where(w => w.BoundingBox.Bottom <= b.Top && w.BoundingBox.Bottom > b.Bottom).ToList();
                var prod = BuildProduto(prodWords);
                if (!string.IsNullOrWhiteSpace(prod.Nome) && prod.Variantes.Any())
                {
                    // Find image for this product row explicitly using Y boundaries
                    var image = pageImages.FirstOrDefault(i => ((i.Bounds.Top + i.Bounds.Bottom) / 2) <= b.Top && ((i.Bounds.Top + i.Bounds.Bottom) / 2) > b.Bottom);
                    if (image != null)
                    {
                        // Extract and save image
                        string firstVariantCode = prod.Variantes.FirstOrDefault()?.Codigo ?? Guid.NewGuid().ToString().Substring(0, 5);
                        string fileName = $"img_{page.Number}_{firstVariantCode}.png";
                        string imgPath = Path.Combine(imagensDir, fileName);

                        try
                        {
                            if (image.TryGetPng(out var pngBytes))
                            {
                                File.WriteAllBytes(imgPath, pngBytes);
                                prod.ImagemPath = imgPath;
                            }
                            else if (image.RawBytes.Length > 0)
                            {
                                // fallback to raw bytes saved as jpg (or whichever format the stream dictates; most are JPEG or PNG embedded)
                                fileName = $"img_{page.Number}_{firstVariantCode}.jpg";
                                imgPath = Path.Combine(imagensDir, fileName);
                                File.WriteAllBytes(imgPath, image.RawBytes.ToArray());
                                prod.ImagemPath = imgPath;
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Could not save image for {prod.Nome}: {ex.Message}");
                        }
                    }

                    produtos.Add(prod);
                }
            }

            return produtos;
        }

        private RivattiProduto BuildProduto(List<Word> words)
        {
            var prod = new RivattiProduto();

            var nomeWords = new List<Word>();
            var specWords = new List<Word>();
            var codWords = new List<Word>();
            var corWords = new List<Word>();
            var embWords = new List<Word>();
            var descWords = new List<Word>();
            var precoWords = new List<Word>();

            foreach (var w in words)
            {
                double x = w.BoundingBox.Left;
                if (x >= 90 && x < 140) nomeWords.Add(w);
                else if (x >= 140 && x < 190) specWords.Add(w);
                else if (x >= 190 && x < 250) codWords.Add(w);
                else if (x >= 250 && x < 320) corWords.Add(w);
                else if (x >= 320 && x < 390) embWords.Add(w);
                else if (x >= 390 && x < 480) descWords.Add(w);
                else if (x >= 480) precoWords.Add(w);
            }

            // Group variants
            var codGroups = codWords.GroupBy(w => Math.Round(w.BoundingBox.Bottom / 5.0) * 5.0).OrderByDescending(g => g.Key).ToList();
            var corGroups = corWords.GroupBy(w => Math.Round(w.BoundingBox.Bottom / 5.0) * 5.0).OrderByDescending(g => g.Key).ToList();

            foreach (var codGroup in codGroups)
            {
                var corGroup = corGroups.FirstOrDefault(g => Math.Abs(g.Key - codGroup.Key) <= 5);
                string codText = string.Join("", codGroup.OrderBy(w => w.BoundingBox.Left).Select(w => w.Text)).Trim(); // keep codes together
                string corText = corGroup != null ? string.Join(" ", corGroup.OrderBy(w => w.BoundingBox.Left).Select(w => w.Text)).Trim() : "";

                prod.Variantes.Add(new RivattiVariante { Codigo = codText, Cor = corText });
            }

            // Cleanup text
            prod.Nome = string.Join(" ", nomeWords.OrderByDescending(w => w.BoundingBox.Bottom).ThenBy(w => w.BoundingBox.Left).Select(w => w.Text));
            // Filter out the repeating 'INTERNET' watermark artifacts
            var watermarkWords = new[] { "PRODUTO", "EXCLUSIVO", "-", "VENDA", "PROIBIDA", "NA", "INTERNET", "NNAA", "IINNTTEERRNNEETT", "NNNAAA", "IIINNNTTTEEERRRNNNEEETTT", "LANÇAMENTO" };
            prod.Nome = string.Join(" ", prod.Nome.Split(' ').Where(s => !watermarkWords.Contains(s.ToUpper()) && s.Length > 0)).Trim();

            prod.Especificacoes = string.Join(" ", specWords.OrderByDescending(w => w.BoundingBox.Bottom).ThenBy(w => w.BoundingBox.Left).Select(w => w.Text));
            prod.Embalagem = string.Join(" ", embWords.OrderByDescending(w => w.BoundingBox.Bottom).ThenBy(w => w.BoundingBox.Left).Select(w => w.Text));
            prod.Descricao = string.Join(" ", descWords.OrderByDescending(w => w.BoundingBox.Bottom).ThenBy(w => w.BoundingBox.Left).Select(w => w.Text));
            prod.Preco = string.Join(" ", precoWords.OrderByDescending(w => w.BoundingBox.Bottom).ThenBy(w => w.BoundingBox.Left).Select(w => w.Text));

            return prod;
        }
    }
}
