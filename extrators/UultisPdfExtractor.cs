using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using MarciaExtrator.Models;

namespace MarciaExtrator.Extrators
{
    public class UultisPdfExtractor
    {
        public List<UultisProduto> ExtrairProdutos(string pdfPath, string imagensDir)
        {
            var produtos = new List<UultisProduto>();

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

        private List<UultisProduto> ProcessPage(Page page, string imagensDir)
        {
            var produtos = new List<UultisProduto>();
            var words = page.GetWords().Where(w => w.BoundingBox.Bottom < 800 && w.BoundingBox.Bottom > 50).ToList();
            if (!words.Any()) return produtos;

            // Logos are images with width approx 63, height 13, X approx 68
            var logoImages = page.GetImages()
                                 .Where(i => i.Bounds.Width >= 50 && i.Bounds.Width <= 75 && i.Bounds.Height >= 10 && i.Bounds.Height <= 20 && i.Bounds.Left < 100)
                                 .OrderByDescending(i => i.Bounds.Bottom)
                                 .ToList();

            if (!logoImages.Any()) return produtos;

            for (int i = 0; i < logoImages.Count; i++)
            {
                var logo = logoImages[i];
                double topBound = logo.Bounds.Bottom + 30; // 30 units above logo to catch the name
                double bottomBound = i == logoImages.Count - 1 ? 50 : logoImages[i + 1].Bounds.Bottom + 30;

                var prodWords = words.Where(w => w.BoundingBox.Bottom <= topBound && w.BoundingBox.Bottom > bottomBound).ToList();
                if (!prodWords.Any()) continue;

                var prod = new UultisProduto();

                // Nome
                var nomeWords = prodWords.Where(w => w.BoundingBox.Left > 150 && w.BoundingBox.Bottom > logo.Bounds.Bottom - 10)
                                         .OrderBy(w => w.BoundingBox.Left).Select(w => w.Text);
                prod.Nome = string.Join(" ", nomeWords);

                // Designer
                var designerLine = prodWords.FirstOrDefault(w => w.Text == "Designer:");
                if (designerLine != null)
                {
                    var dWords = prodWords.Where(w => w.BoundingBox.Left > designerLine.BoundingBox.Right && Math.Abs(w.BoundingBox.Bottom - designerLine.BoundingBox.Bottom) < 5)
                                          .OrderBy(w => w.BoundingBox.Left).Select(w => w.Text);
                    prod.Designer = string.Join(" ", dWords);
                }

                // Categoria
                var catWords = prodWords.Where(w => w.BoundingBox.Left < 150 && w.BoundingBox.Bottom < logo.Bounds.Bottom - 30)
                                        .GroupBy(w => Math.Round(w.BoundingBox.Bottom / 5.0) * 5.0)
                                        .OrderBy(g => g.Key)
                                        .FirstOrDefault();
                if (catWords != null)
                {
                    // Take the words from the lowest Y line on the left
                    prod.Categoria = string.Join(" ", catWords.OrderBy(w => w.BoundingBox.Left).Select(w => w.Text));
                }

                // Product Image
                var pImage = page.GetImages().FirstOrDefault(img =>
                    img.Bounds.Bottom <= topBound &&
                    img.Bounds.Bottom > bottomBound &&
                    img.Bounds.Width > 50 &&
                    img.Bounds.Height > 25 &&
                    img.Bounds.Left < 120);

                if (pImage != null)
                {
                    string safeName = string.IsNullOrWhiteSpace(prod.Nome) ? Guid.NewGuid().ToString().Substring(0, 5) : string.Join("_", prod.Nome.Split(Path.GetInvalidFileNameChars()));
                    string fileName = $"uultis_img_{page.Number}_{safeName.Replace(" ", "")}.jpg";
                    string imgPath = Path.Combine(imagensDir, fileName);

                    try
                    {
                        if (pImage.TryGetPng(out var pngBytes)) File.WriteAllBytes(imgPath, pngBytes);
                        else if (pImage.RawBytes.Length > 0) File.WriteAllBytes(imgPath, pImage.RawBytes.ToArray());
                        prod.ImagemPath = imgPath;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Could not save image: {ex.Message}");
                    }
                }

                // Parse variants based on Table Type
                bool isTecido = prodWords.Any(w => w.Text == "TECIDO" || w.Text == "COURO");

                var yLines = prodWords.GroupBy(w => Math.Round(w.BoundingBox.Bottom / 5.0) * 5.0)
                                      .OrderByDescending(g => g.Key).ToList();

                string currentDim = "";
                string currentCod = "";
                string currentAcab = "";

                if (!isTecido)
                {
                    // Type 1: ACABAMENTO
                    foreach (var line in yLines)
                    {
                        if (line.Any(w => w.Text == "ACABAMENTO" || w.Text == "CÓDIGO")) continue;

                        var dimWords = line.Where(w => w.BoundingBox.Left < 200 && w.BoundingBox.Right > 130).OrderBy(w => w.BoundingBox.Left).Select(w => w.Text).ToList();
                        if (dimWords.Any(w => w.Contains(",") || w.Contains("x"))) currentDim = string.Join(" ", dimWords);

                        var codWords = line.Where(w => w.BoundingBox.Left >= 270 && w.BoundingBox.Left < 330).OrderBy(w => w.BoundingBox.Left).Select(w => w.Text).ToList();
                        if (codWords.Any()) currentCod = string.Join(" ", codWords);

                        var precoWord = line.Where(w => w.BoundingBox.Left >= 500).OrderBy(w => w.BoundingBox.Left).FirstOrDefault();

                        // Some lines don't have prices, they might just be extra text (like OBSERVATIONS)
                        if (precoWord != null && double.TryParse(precoWord.Text, out _))
                        {
                            var acabWords = line.Where(w => w.BoundingBox.Left >= 330 && w.BoundingBox.Right < 510).OrderBy(w => w.BoundingBox.Left).Select(w => w.Text).ToList();
                            string acabText = string.Join(" ", acabWords);

                            prod.Variantes.Add(new UultisVariante
                            {
                                Dimensoes = currentDim,
                                Codigo = currentCod,
                                Acabamento = acabText,
                                Precos = new Dictionary<string, string> { { "Preço", precoWord.Text } }
                            });
                        }
                    }
                }
                else
                {
                    // Type 2: TECIDO / COURO Grid
                    var activeGrades = new List<Word>();

                    foreach (var line in yLines)
                    {
                        if (line.Any(w => w.Text == "TECIDO" || w.Text == "COURO" || w.Text == "MEDIDAS")) continue;

                        var headerCheck = line.Where(w => w.BoundingBox.Left > 250 && (w.Text == "A12" || w.Text == "A8" || w.Text == "AA" || w.Text == "G8" || w.Text == "G2" || w.Text.StartsWith("A") || w.Text.StartsWith("G")) && w.Text.Length <= 3).ToList();
                        if (headerCheck.Any())
                        {
                            activeGrades = line.Where(w => w.BoundingBox.Left > 250).OrderBy(w => w.BoundingBox.Left).ToList();
                            continue;
                        }

                        var dimWords = line.Where(w => w.BoundingBox.Left < 200 && w.BoundingBox.Right > 130).OrderBy(w => w.BoundingBox.Left).Select(w => w.Text).ToList();
                        if (dimWords.Any(w => w.Contains(",") || w.Contains("x"))) currentDim = string.Join(" ", dimWords);

                        var codWords = line.Where(w => w.BoundingBox.Left >= 180 && w.BoundingBox.Left < 275).OrderBy(w => w.BoundingBox.Left).Select(w => w.Text).ToList();
                        if (codWords.Any(w => w.Length >= 6 && w.All(char.IsDigit)))
                            currentCod = string.Join(" ", codWords.Where(w => w.Length >= 6 && w.All(char.IsDigit)));

                        var possiblePrices = line.Where(w => w.BoundingBox.Left > 250 && double.TryParse(w.Text, out _)).ToList();

                        // If it has prices, map them!
                        if (possiblePrices.Count >= 2)
                        {
                            var pricesDict = new Dictionary<string, string>();
                            foreach (var price in possiblePrices)
                            {
                                // match with nearest active grade header
                                var grade = activeGrades.OrderBy(g => Math.Abs(g.BoundingBox.Left - price.BoundingBox.Left)).FirstOrDefault();
                                string gradeName = grade != null ? grade.Text : "";
                                if (!string.IsNullOrEmpty(gradeName) && !pricesDict.ContainsKey(gradeName))
                                {
                                    pricesDict[gradeName] = price.Text;
                                }
                            }

                            if (pricesDict.Count > 0)
                            {
                                prod.Variantes.Add(new UultisVariante
                                {
                                    Dimensoes = currentDim,
                                    Codigo = currentCod,
                                    Acabamento = currentAcab,
                                    Precos = pricesDict
                                });
                            }
                        }
                        else
                        {
                            // It's an acabamento description line
                            var textWords = line.Where(w => w.BoundingBox.Left > 250).OrderBy(w => w.BoundingBox.Left).Select(w => w.Text).ToList();
                            if (textWords.Any()) currentAcab = string.Join(" ", textWords);
                        }
                    }
                }

                if (!string.IsNullOrWhiteSpace(prod.Nome) || prod.Variantes.Any())
                {
                    produtos.Add(prod);
                }
            }

            return produtos;
        }
    }
}
