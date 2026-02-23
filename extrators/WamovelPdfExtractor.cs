using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using MarciaExtrator.Models;
using UglyToad.PdfPig;

namespace MarciaExtrator.Extrators
{
    public class WamovelPdfExtractor
    {
        public List<WamovelProduto> ExtrairProdutos(string pdfPath, string imagensDir)
        {
            var produtos = new List<WamovelProduto>();

            if (!Directory.Exists(imagensDir))
            {
                Directory.CreateDirectory(imagensDir);
            }

            using (PdfDocument document = PdfDocument.Open(pdfPath))
            {
                // Skip cover pages if any, usually first 2-3 pages. Let's process all pages.
                for (int p = 1; p <= document.NumberOfPages; p++)
                {
                    var page = document.GetPage(p);
                    var words = page.GetWords().ToList();
                    var images = page.GetImages().ToList();

                    if (!words.Any()) continue;

                    // Find Product Names: X < 120, Font Size > 14
                    // Note: Font size in PdfPig is read per letter.
                    var nameWords = words.Where(w => w.BoundingBox.Left < 150 &&
                                                    w.Letters.Any() && w.Letters[0].PointSize >= 15 &&
                                                    !w.Text.Contains("Página") && !w.Text.Contains("WAMOVEL") &&
                                                    !w.Text.Equals("ACABAMENTOS", StringComparison.OrdinalIgnoreCase))
                                         .ToList();

                    if (!nameWords.Any()) continue;

                    // Group name words that are on the same Y line (within 10 points) into Blocks
                    var blocks = new List<ProductBlock>();
                    foreach (var nw in nameWords.OrderByDescending(w => w.BoundingBox.Bottom))
                    {
                        var tgt = blocks.FirstOrDefault(b => Math.Abs(b.TopY - nw.BoundingBox.Bottom) < 15);
                        if (tgt != null)
                        {
                            tgt.NameWords.Add(nw);
                        }
                        else
                        {
                            blocks.Add(new ProductBlock { TopY = nw.BoundingBox.Top, NameWords = new List<UglyToad.PdfPig.Content.Word> { nw } });
                        }
                    }

                    // Order blocks descending by Y
                    blocks = blocks.OrderByDescending(b => b.TopY).ToList();

                    for (int i = 0; i < blocks.Count; i++)
                    {
                        var currentBlock = blocks[i];
                        double topY = currentBlock.TopY + 20; // add some padding
                        double bottomY = (i < blocks.Count - 1) ? blocks[i + 1].TopY : 0; // go down to the next product

                        var blockWords = words.Where(w => w.BoundingBox.Bottom < topY && w.BoundingBox.Bottom > bottomY).ToList();
                        if (blockWords.Count < 5) continue; // too empty

                        var prod = new WamovelProduto();

                        // 1. Name
                        currentBlock.NameWords = currentBlock.NameWords.OrderBy(w => w.BoundingBox.Left).ToList();
                        prod.Nome = string.Join(" ", currentBlock.NameWords.Select(w => w.Text));

                        // 2. Extra description under the name (if any, like C/ Braço or Palha)
                        var descWords = blockWords.Where(w => w.BoundingBox.Left < 150 &&
                                                              w.BoundingBox.Bottom < currentBlock.NameWords.Min(n => n.BoundingBox.Bottom) - 5 &&
                                                              w.BoundingBox.Bottom > currentBlock.NameWords.Min(n => n.BoundingBox.Bottom) - 30)
                                                  .OrderByDescending(w => w.BoundingBox.Bottom)
                                                  .ThenBy(w => w.BoundingBox.Left).ToList();
                        if (descWords.Any())
                        {
                            prod.Descricao = string.Join(" ", descWords.Select(w => w.Text));
                            if (!string.IsNullOrEmpty(prod.Descricao))
                            {
                                prod.Nome += " - " + prod.Descricao;
                            }
                        }

                        // 3. Dimensions
                        // Usually top right: A-81 P-59 L-49
                        var dimTopRight = blockWords.Where(w => w.BoundingBox.Right > 450 && Math.Abs(w.BoundingBox.Bottom - currentBlock.NameWords.Min(n => n.BoundingBox.Bottom)) < 40)
                                                    .OrderBy(w => w.BoundingBox.Left).ToList();
                        if (dimTopRight.Any())
                        {
                            prod.Medidas = string.Join(" ", dimTopRight.Select(w => w.Text));
                        }

                        // 4. Image
                        // Find an image inside this block's Y boundaries (left side)
                        var img = images.FirstOrDefault(im => (im.Bounds.Top + im.Bounds.Bottom) / 2 <= topY && (im.Bounds.Top + im.Bounds.Bottom) / 2 >= bottomY && im.Bounds.Left < 200);
                        if (img != null)
                        {
                            string safeName = string.Join("_", prod.Nome.Split(Path.GetInvalidFileNameChars())).Replace(" ", "");
                            safeName = safeName.Substring(0, Math.Min(30, safeName.Length));
                            string ext = ".png"; // uglytoad images are usually easier to dump as png
                            string fileName = $"wamovel_img_{page.Number}_{safeName}{ext}";
                            string imgPath = Path.Combine(imagensDir, fileName);

                            try
                            {
                                if (img.TryGetPng(out var pngBytes))
                                {
                                    File.WriteAllBytes(imgPath, pngBytes);
                                    prod.ImagemPath = imgPath;
                                }
                                else if (img.RawBytes != null)
                                {
                                    File.WriteAllBytes(imgPath.Replace(".png", ".jpg"), img.RawBytes.ToArray());
                                    prod.ImagemPath = imgPath.Replace(".png", ".jpg");
                                }
                            }
                            catch { }
                        }

                        // 5. Parse Matrix Table
                        ParseTable(blockWords, prod);

                        produtos.Add(prod);
                    }
                }
            }

            return produtos;
        }

        private void ParseTable(List<UglyToad.PdfPig.Content.Word> words, WamovelProduto prod)
        {
            // The table is identified by "TECIDO", "QUAD", "RET", "OVAL" on the left column (X roughly 100-200)
            // And prices "R$" on the right side.
            // Let's find the header rows first. The header row is the one holding "TECIDO" or above the first "R$".

            var rowAnchors = words.Where(w => w.Text == "R$").Select(w => w.BoundingBox.Bottom).ToList();
            if (!rowAnchors.Any()) return;

            // Average line height is about 14 points. Group R$ rows
            var distinctRows = new List<double>();
            foreach (var r in rowAnchors.OrderByDescending(v => v))
            {
                if (!distinctRows.Any() || Math.Abs(distinctRows.Last() - r) > 8)
                {
                    distinctRows.Add(r);
                }
            }

            // Also find the row label. Everything on the left of R$ for that Y line.
            // The table headers are above the top-most R$ row.
            double topRRowY = distinctRows.First();
            double headerBoxBottom = topRRowY + 10;
            double headerBoxTop = topRRowY + 70; // headers can be multi-line

            // Get all words that are in the header block and X > 210 (price columns)
            var headerWords = words.Where(w => w.BoundingBox.Bottom >= headerBoxBottom && w.BoundingBox.Top <= headerBoxTop && w.BoundingBox.Left > 230).ToList();

            // To group headers by column, we look at the R$ occurrences of the first row to determine column boundaries.
            var firstRowRs = words.Where(w => w.Text == "R$" && Math.Abs(w.BoundingBox.Bottom - topRRowY) < 5).OrderBy(w => w.BoundingBox.Left).ToList();

            var columns = new List<ColumnBoundary>();
            for (int i = 0; i < firstRowRs.Count; i++)
            {
                double leftBound = (i == 0) ? 230 : firstRowRs[i].BoundingBox.Left - 20;
                double rightBound = (i == firstRowRs.Count - 1) ? 600 : firstRowRs[i + 1].BoundingBox.Left - 20;

                var colHdrWords = headerWords.Where(w => ((w.BoundingBox.Left + w.BoundingBox.Right) / 2) >= leftBound && ((w.BoundingBox.Left + w.BoundingBox.Right) / 2) <= rightBound)
                                             .OrderByDescending(w => w.BoundingBox.Bottom).ThenBy(w => w.BoundingBox.Left).ToList();

                string hdrText = string.Join(" ", colHdrWords.Select(w => w.Text)).Replace(" R$", "").Trim();
                if (string.IsNullOrEmpty(hdrText)) hdrText = $"Opcao {i + 1}"; // Fallback

                columns.Add(new ColumnBoundary { Left = leftBound, Right = rightBound, Name = hdrText });
            }

            // Now read each line of the matrix
            foreach (var rowY in distinctRows.OrderByDescending(y => y))
            {
                var rowWords = words.Where(w => Math.Abs(w.BoundingBox.Bottom - rowY) < 5).ToList();

                // Row Label (Tecido / Dimensão)
                var labelWords = rowWords.Where(w => w.BoundingBox.Right < columns.First().Left).OrderBy(w => w.BoundingBox.Left).ToList();
                string rowLabel = string.Join(" ", labelWords.Select(w => w.Text));

                // Sometimes the cell is multiline and the label is slightly above the R$
                if (string.IsNullOrWhiteSpace(rowLabel))
                {
                    var aboveRowWords = words.Where(w => w.BoundingBox.Bottom > rowY && w.BoundingBox.Bottom < rowY + 14 && w.BoundingBox.Right < columns.First().Left).OrderBy(w => w.BoundingBox.Left).ToList();
                    rowLabel = string.Join(" ", aboveRowWords.Select(w => w.Text));
                }

                if (string.IsNullOrWhiteSpace(rowLabel)) continue;

                var variante = new WamovelVariante
                {
                    Tecido = rowLabel
                };

                // Prices for each column
                foreach (var col in columns)
                {
                    var priceWords = rowWords.Where(w => ((w.BoundingBox.Left + w.BoundingBox.Right) / 2) >= col.Left && ((w.BoundingBox.Left + w.BoundingBox.Right) / 2) <= col.Right && w.Text != "R$")
                                             .OrderBy(w => w.BoundingBox.Left).ToList();
                    string priceText = string.Join(" ", priceWords.Select(w => w.Text));
                    if (!string.IsNullOrWhiteSpace(priceText))
                    {
                        variante.Precos[col.Name] = priceText;
                    }
                }

                if (variante.Precos.Any())
                {
                    prod.Variantes.Add(variante);
                }
            }
        }
    }

    public class ProductBlock
    {
        public double TopY { get; set; }
        public List<UglyToad.PdfPig.Content.Word> NameWords { get; set; } = new List<UglyToad.PdfPig.Content.Word>();
    }

    public class ColumnBoundary
    {
        public double Left { get; set; }
        public double Right { get; set; }
        public string Name { get; set; } = string.Empty;
    }
}
