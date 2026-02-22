using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using MarciaExtrator.Models;

namespace MarciaExtrator.Extrators
{
    public class ArtesianPdfExtractor
    {
        public List<ArtesianProduto> ExtrairProdutos(string pdfPath, string imagensDir)
        {
            var produtos = new List<ArtesianProduto>();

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

        private List<ArtesianProduto> ProcessPage(Page page, string imagensDir)
        {
            var produtos = new List<ArtesianProduto>();
            var words = page.GetWords().ToList();
            if (!words.Any()) return produtos;

            var pageImages = page.GetImages().Where(i => i.Bounds.Width > 50).ToList();

            // Find product markers
            var codWords = words.Where(w => w.Text.Equals("cod.", StringComparison.OrdinalIgnoreCase) || w.Text.Equals("Cód.", StringComparison.OrdinalIgnoreCase))
                                .OrderByDescending(w => w.BoundingBox.Bottom).ToList();

            foreach (var codWord in codWords)
            {
                var prod = new ArtesianProduto();

                // Name
                var nameWords = words.Where(w => w.BoundingBox.Left < 200 && w.BoundingBox.Bottom > codWord.BoundingBox.Bottom + 2 && w.BoundingBox.Bottom < codWord.BoundingBox.Bottom + 25)
                                     .OrderByDescending(w => w.BoundingBox.Bottom).ThenBy(w => w.BoundingBox.Left).ToList();
                prod.Nome = string.Join(" ", nameWords.Select(w => w.Text));

                // Code
                var codValueWords = words.Where(w => w.BoundingBox.Left > codWord.BoundingBox.Right && w.BoundingBox.Left < 150 && Math.Abs(w.BoundingBox.Bottom - codWord.BoundingBox.Bottom) < 5)
                                         .OrderBy(w => w.BoundingBox.Left).ToList();
                prod.Codigo = string.Join(" ", codValueWords.Select(w => w.Text));

                // Prazo
                var prazoWord = words.Where(w => w.Text == "PRAZO" && w.BoundingBox.Bottom < codWord.BoundingBox.Bottom)
                                     .OrderByDescending(w => w.BoundingBox.Bottom).FirstOrDefault();

                if (prazoWord != null)
                {
                    var prazoLine = words.Where(w => Math.Abs(w.BoundingBox.Bottom - prazoWord.BoundingBox.Bottom) < 3)
                                         .OrderBy(w => w.BoundingBox.Left).ToList();
                    prod.PrazoEntrega = string.Join(" ", prazoLine.Select(w => w.Text));
                }

                // Dimensoes (LAP)
                var lapWord = words.Where(w => w.Text == "LAP:" && w.BoundingBox.Bottom < codWord.BoundingBox.Bottom)
                                   .OrderByDescending(w => w.BoundingBox.Bottom).FirstOrDefault();

                if (lapWord != null && (prazoWord == null || lapWord.BoundingBox.Bottom < prazoWord.BoundingBox.Bottom))
                {
                    var lapLine = words.Where(w => Math.Abs(w.BoundingBox.Bottom - lapWord.BoundingBox.Bottom) < 3)
                                       .OrderBy(w => w.BoundingBox.Left).ToList();
                    prod.Dimensoes = string.Join(" ", lapLine.Select(w => w.Text));
                }

                // Image
                var image = pageImages.OrderByDescending(i => i.Bounds.Bottom)
                                      .FirstOrDefault(i => i.Bounds.Bottom < codWord.BoundingBox.Bottom + 10);
                if (image != null && lapWord != null && image.Bounds.Bottom >= lapWord.BoundingBox.Bottom - 10)
                {
                    string safeCode = string.IsNullOrWhiteSpace(prod.Codigo) ? Guid.NewGuid().ToString().Substring(0, 5) : prod.Codigo;
                    string fileName = $"artesian_img_{page.Number}_{safeCode}.jpg";
                    string imgPath = Path.Combine(imagensDir, fileName);

                    try
                    {
                        if (image.TryGetPng(out var pngBytes))
                        {
                            File.WriteAllBytes(imgPath, pngBytes);
                        }
                        else if (image.RawBytes.Length > 0)
                        {
                            File.WriteAllBytes(imgPath, image.RawBytes.ToArray());
                        }
                        prod.ImagemPath = imgPath;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Could not save image for {prod.Nome}: {ex.Message}");
                    }
                }

                // Table Logic
                double tableTop = codWord.BoundingBox.Bottom - 5;
                double tableBottom = prazoWord?.BoundingBox.Bottom ?? (lapWord?.BoundingBox.Bottom ?? 0);

                var tableWords = words.Where(w => w.BoundingBox.Bottom < tableTop && w.BoundingBox.Bottom > tableBottom && w.BoundingBox.Left > 140).ToList();

                var precoWords = tableWords.Where(w => w.Text == "R$").OrderByDescending(w => w.BoundingBox.Bottom).ToList();
                var estrBlocks = GroupColumnBlocks(tableWords, 150, 250);
                var encBlocks = GroupColumnBlocks(tableWords, 255, 360);
                var assBlocks = GroupColumnBlocks(tableWords, 365, 460);

                foreach (var pWord in precoWords)
                {
                    double y = pWord.BoundingBox.Bottom;

                    var precoValueWords = tableWords.Where(w => w.BoundingBox.Left > pWord.BoundingBox.Right && Math.Abs(w.BoundingBox.Bottom - y) < 3)
                                                    .OrderBy(w => w.BoundingBox.Left).ToList();
                    string precoStr = string.Join(" ", precoValueWords.Select(w => w.Text));

                    var varObj = new ArtesianVariante { PrecoVarejo = "R$ " + precoStr };

                    if (estrBlocks.Any()) varObj.Estrutura = GetClosestBlock(estrBlocks, y);
                    if (encBlocks.Any()) varObj.Encosto = GetClosestBlock(encBlocks, y);
                    if (assBlocks.Any()) varObj.Assento = GetClosestBlock(assBlocks, y);

                    prod.Variantes.Add(varObj);
                }

                if (!string.IsNullOrWhiteSpace(prod.Nome) || !string.IsNullOrWhiteSpace(prod.Codigo))
                {
                    produtos.Add(prod);
                }
            }

            return produtos;
        }

        private List<(double Y, string Text)> GroupColumnBlocks(List<Word> words, double minX, double maxX)
        {
            var colWords = words.Where(w => w.BoundingBox.Left >= minX && w.BoundingBox.Left <= maxX).ToList();
            var groups = colWords.GroupBy(w => Math.Round(w.BoundingBox.Bottom / 2.0) * 2.0)
                                 .OrderByDescending(g => g.Key)
                                 .Select(g => (Y: g.Average(w => w.BoundingBox.Bottom), Text: string.Join(" ", g.OrderBy(w => w.BoundingBox.Left).Select(w => w.Text))))
                                 .ToList();
            return groups;
        }

        private string GetClosestBlock(List<(double Y, string Text)> blocks, double targetY)
        {
            return blocks.OrderBy(b => Math.Abs(b.Y - targetY)).First().Text;
        }
    }
}
