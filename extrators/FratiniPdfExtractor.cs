using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using MarciaExtrator.Models;

namespace MarciaExtrator.Extrators
{
    public class FratiniPdfExtractor
    {
        public List<FratiniProduto> ExtrairProdutos(string pdfPath, string imagensDir)
        {
            var produtos = new List<FratiniProduto>();

            if (!Directory.Exists(imagensDir))
            {
                Directory.CreateDirectory(imagensDir);
            }

            using (var document = PdfDocument.Open(pdfPath))
            {
                foreach (var page in document.GetPages())
                {
                    produtos.AddRange(ProcessPage(page, imagensDir));
                }
            }

            return produtos;
        }

        private List<FratiniProduto> ProcessPage(Page page, string imagensDir)
        {
            var produtos = new List<FratiniProduto>();
            var words = page.GetWords().Where(w => w.BoundingBox.Bottom < 800 && w.BoundingBox.Bottom > 50).ToList();
            if (!words.Any()) return produtos;

            // Get images, filter out small icons
            var images = page.GetImages()
                             .Where(i => i.Bounds.Width > 20 && i.Bounds.Left > 60 && i.Bounds.Left < 150)
                             .OrderByDescending(i => i.Bounds.Bottom)
                             .ToList();

            if (!images.Any()) return produtos;

            for (int i = 0; i < images.Count; i++)
            {
                var img = images[i];
                double imgCenterY = img.Bounds.Bottom + (img.Bounds.Height / 2.0);

                double topBound = i == 0 ? page.Height : (images[i - 1].Bounds.Bottom + (images[i - 1].Bounds.Height / 2.0) + imgCenterY) / 2.0;
                double bottomBound = i == images.Count - 1 ? 0 : (images[i + 1].Bounds.Bottom + (images[i + 1].Bounds.Height / 2.0) + imgCenterY) / 2.0;

                var prodWords = words.Where(w => w.BoundingBox.Bottom < topBound && w.BoundingBox.Bottom > bottomBound).ToList();
                if (!prodWords.Any()) continue;

                var prod = new FratiniProduto();

                // Nome Comercial
                var nomeWords = prodWords.Where(w => w.BoundingBox.Left < 90)
                                         .GroupBy(w => Math.Round(w.BoundingBox.Bottom / 5.0) * 5.0)
                                         .OrderByDescending(g => g.Key)
                                         .Select(g => string.Join(" ", g.OrderBy(w => w.BoundingBox.Left).Select(w => w.Text)));
                prod.NomeComercial = string.Join(" ", nomeWords);

                // Descrição
                var descWords = prodWords.Where(w => w.BoundingBox.Left >= 130 && w.BoundingBox.Left < 230)
                                         .GroupBy(w => Math.Round(w.BoundingBox.Bottom / 5.0) * 5.0)
                                         .OrderByDescending(g => g.Key)
                                         .Select(g => string.Join(" ", g.OrderBy(w => w.BoundingBox.Left).Select(w => w.Text)));
                prod.Descricao = string.Join(" ", descWords);

                // Selo
                var seloWords = prodWords.Where(w => w.BoundingBox.Left >= 235 && w.BoundingBox.Left < 280)
                                         .GroupBy(w => Math.Round(w.BoundingBox.Bottom / 5.0) * 5.0)
                                         .OrderByDescending(g => g.Key)
                                         .Select(g => string.Join(" ", g.OrderBy(w => w.BoundingBox.Left).Select(w => w.Text)));
                prod.Selo = string.Join(" ", seloWords);

                // Extract and save image
                string safeName = string.IsNullOrWhiteSpace(prod.NomeComercial) ? Guid.NewGuid().ToString().Substring(0, 5) : string.Join("_", prod.NomeComercial.Split(Path.GetInvalidFileNameChars()));
                string fileName = $"fratini_img_{page.Number}_{safeName.Replace(" ", "")}.jpg";
                string imgPath = Path.Combine(imagensDir, fileName);

                try
                {
                    if (img.TryGetPng(out var pngBytes))
                    {
                        File.WriteAllBytes(imgPath, pngBytes);
                    }
                    else if (img.RawBytes.Length > 0)
                    {
                        File.WriteAllBytes(imgPath, img.RawBytes.ToArray());
                    }
                    prod.ImagemPath = imgPath;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Could not save image: {ex.Message}");
                }

                // Variants (Cores, Codigo Comercial, Preços)
                var codigoWords = prodWords.Where(w => w.BoundingBox.Left >= 330 && w.BoundingBox.Left < 400).ToList();
                var variantLinesY = codigoWords.GroupBy(w => Math.Round(w.BoundingBox.Bottom / 5.0) * 5.0)
                                               .OrderByDescending(g => g.Key)
                                               .Select(g => g.Average(w => w.BoundingBox.Bottom)).ToList();

                var prices30 = prodWords.Where(w => w.BoundingBox.Left >= 400 && w.BoundingBox.Left < 440)
                                        .GroupBy(w => Math.Round(w.BoundingBox.Bottom / 5.0) * 5.0)
                                        .Select(g => new { Y = g.Average(w => w.BoundingBox.Bottom), Text = string.Join(" ", g.OrderBy(w => w.BoundingBox.Left).Select(w => w.Text)) }).ToList();

                var prices45 = prodWords.Where(w => w.BoundingBox.Left >= 440 && w.BoundingBox.Left < 480)
                                        .GroupBy(w => Math.Round(w.BoundingBox.Bottom / 5.0) * 5.0)
                                        .Select(g => new { Y = g.Average(w => w.BoundingBox.Bottom), Text = string.Join(" ", g.OrderBy(w => w.BoundingBox.Left).Select(w => w.Text)) }).ToList();

                var prices60 = prodWords.Where(w => w.BoundingBox.Left >= 480 && w.BoundingBox.Left < 550)
                                        .GroupBy(w => Math.Round(w.BoundingBox.Bottom / 5.0) * 5.0)
                                        .Select(g => new { Y = g.Average(w => w.BoundingBox.Bottom), Text = string.Join(" ", g.OrderBy(w => w.BoundingBox.Left).Select(w => w.Text)) }).ToList();

                foreach (var vy in variantLinesY)
                {
                    var cores = prodWords.Where(w => w.BoundingBox.Left >= 280 && w.BoundingBox.Left < 330 && Math.Abs(w.BoundingBox.Bottom - vy) < 5)
                                         .OrderBy(w => w.BoundingBox.Left).Select(w => w.Text);
                    var codigos = prodWords.Where(w => w.BoundingBox.Left >= 330 && w.BoundingBox.Left < 400 && Math.Abs(w.BoundingBox.Bottom - vy) < 5)
                                           .OrderBy(w => w.BoundingBox.Left).Select(w => w.Text);

                    var v = new FratiniVariante
                    {
                        Cores = string.Join(" ", cores),
                        CodigoComercial = string.Join(" ", codigos)
                    };

                    var p30 = prices30.OrderBy(p => Math.Abs(p.Y - vy)).FirstOrDefault();
                    if (p30 != null) v.Preco30Dias = p30.Text;

                    var p45 = prices45.OrderBy(p => Math.Abs(p.Y - vy)).FirstOrDefault();
                    if (p45 != null) v.Preco45Dias = p45.Text;

                    var p60 = prices60.OrderBy(p => Math.Abs(p.Y - vy)).FirstOrDefault();
                    if (p60 != null) v.Preco60Dias = p60.Text;

                    prod.Variantes.Add(v);
                }

                // If NomeComercial or Descrição is captured, or we have variants, add the product
                if (!string.IsNullOrWhiteSpace(prod.NomeComercial) || prod.Variantes.Any())
                {
                    produtos.Add(prod);
                }
            }

            return produtos;
        }
    }
}
