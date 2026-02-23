using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using OfficeOpenXml;
using OfficeOpenXml.Drawing;
using MarciaExtrator.Models;

namespace MarciaExtrator.Extrators
{
    public class SalvaExcelExtractor
    {
        public List<SalvaProduto> ExtrairProdutos(string excelPath, string imagensDir)
        {
            var produtos = new List<SalvaProduto>();

            if (!Directory.Exists(imagensDir))
            {
                Directory.CreateDirectory(imagensDir);
            }

            // EPPlus License requirement for version 8+
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            using (var package = new ExcelPackage(new FileInfo(excelPath)))
            {
                // Let's assume the first worksheet is the one with the table
                var worksheet = package.Workbook.Worksheets.FirstOrDefault();

                if (worksheet == null)
                    return produtos;

                // Dictionary to look up images fast by row
                // The key is the row where the top left corner of the drawing resides
                var imagesByRow = new Dictionary<int, ExcelPicture>();

                foreach (var drawing in worksheet.Drawings)
                {
                    if (drawing is ExcelPicture picture)
                    {
                        var row = picture.From.Row + 1; // 1-based index in EPPlus indexing
                        // If multiple images are around the same row, pick the first
                        if (!imagesByRow.ContainsKey(row))
                        {
                            imagesByRow[row] = picture;
                        }
                    }
                }

                // Table structure (from the screenshot):
                // Column B: FOTO
                // Column C: MODELO (merged cells across the rows of that model)
                // Column D: DESCRIÇÃO VERSÃO
                // Column E: MEDIDA
                // Column F: TIPO A
                // Column G: TIPO B
                // Column H: TIPO C
                // Column I: TIPO D

                // Let's find where the actual list starts via headers.
                // Or simply start from row 20ish where the "SOFAS" header / "AGRESTE" begins.
                // We'll iterate the whole sheet to be safe and detect the Model column strings.

                int totalRows = worksheet.Dimension.End.Row;

                // Keep track of the current category (SOFAS, POLTRONAS, etc.)
                // Usually a single cell spanning multiple columns with blue background and bold text.
                // For simplicity, let's keep it empty for now unless we find a clear single string in col D or E that has no other data.
                string currentCategory = "";

                // Let's read row by row and group by the Model cell merges.
                var mergedCells = worksheet.MergedCells;

                // We want to skip header rows.
                for (int row = 1; row <= totalRows; row++)
                {
                    // If row has "SOFAS" in Column E, take it as category
                    var possibleCategory = worksheet.Cells[row, 4].Text.Trim();
                    if (!string.IsNullOrEmpty(possibleCategory) && string.IsNullOrEmpty(worksheet.Cells[row, 3].Text) && string.IsNullOrEmpty(worksheet.Cells[row, 6].Text))
                    {
                        // Could be a category header row
                        if (possibleCategory.Length > 3 && possibleCategory.Length < 30)
                        {
                            currentCategory = possibleCategory;
                            continue;
                        }
                    }

                    string modelo = GetMergedCellValue(worksheet, row, 3); // Column C

                    if (string.IsNullOrWhiteSpace(modelo) || modelo == "MODELO")
                    {
                        continue; // empty row or header row
                    }

                    // A new row with a valid model. Let's make sure it's not already processed
                    // as part of a merge. We'll simply find the bounds of this merge to process the whole product block at once.
                    int startRow = row;
                    int endRow = row;

                    // Calculate merge bounds for this model cell
                    var mergeAddress = worksheet.Cells[row, 3].Merge ? worksheet.MergedCells[row, 3] : null;
                    if (mergeAddress != null)
                    {
                        var address = new ExcelAddress(mergeAddress);
                        startRow = address.Start.Row;
                        endRow = address.End.Row;
                    }

                    // To avoid processing the same block multiple times
                    if (row > startRow) continue;

                    var produto = new SalvaProduto
                    {
                        Nome = modelo,
                        Categoria = currentCategory
                    };

                    // Extract Image
                    // Look around the block rows (and nearby) for the image in Column B
                    ExcelPicture prodImage = null;
                    for (int r = startRow; r <= endRow; r++)
                    {
                        if (imagesByRow.TryGetValue(r, out prodImage) ||
                            imagesByRow.TryGetValue(r - 1, out prodImage) ||
                            imagesByRow.TryGetValue(r + 1, out prodImage))
                        {
                            break;
                        }
                    }

                    if (prodImage != null && prodImage.Image != null)
                    {
                        string safeName = string.Join("_", produto.Nome.Split(Path.GetInvalidFileNameChars())).Replace(" ", "");
                        string ext = prodImage.Image.Type.ToString().ToLower() == "png" ? ".png" : ".jpg";
                        string fileName = $"salva_img_{row}_{safeName}{ext}";
                        string imgPath = Path.Combine(imagensDir, fileName);

                        try
                        {
                            File.WriteAllBytes(imgPath, prodImage.Image.ImageBytes);
                            produto.ImagemPath = imgPath;
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Erro salvando imagem: {ex.Message}");
                        }
                    }

                    // Process variants inside the merge bounds
                    for (int r = startRow; r <= endRow; r++)
                    {
                        string desc = worksheet.Cells[r, 4].Text.Trim(); // Col D
                        string medida = worksheet.Cells[r, 5].Text.Trim(); // Col E

                        // Ignore empty variant rows or informational rows without names
                        if (string.IsNullOrEmpty(desc) || desc.Equals("DESCRIÇÃO VERSÃO", StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        // Informational rows often span across but have no 'MEDIDA' and no prices
                        if (!string.IsNullOrEmpty(desc) && string.IsNullOrEmpty(medida) && string.IsNullOrEmpty(worksheet.Cells[r, 6].Text))
                        {
                            continue;
                        }

                        var variante = new SalvaVariante
                        {
                            Descricao = desc,
                            Medida = medida
                        };

                        string precoA = worksheet.Cells[r, 6].Text.Trim();
                        string precoB = worksheet.Cells[r, 7].Text.Trim();
                        string precoC = worksheet.Cells[r, 8].Text.Trim();
                        string precoD = worksheet.Cells[r, 9].Text.Trim();

                        if (!string.IsNullOrWhiteSpace(precoA)) variante.Precos["TIPO A"] = precoA;
                        if (!string.IsNullOrWhiteSpace(precoB)) variante.Precos["TIPO B"] = precoB;
                        if (!string.IsNullOrWhiteSpace(precoC)) variante.Precos["TIPO C"] = precoC;
                        if (!string.IsNullOrWhiteSpace(precoD)) variante.Precos["TIPO D"] = precoD;

                        produto.Variantes.Add(variante);
                    }

                    if (produto.Variantes.Any())
                    {
                        produtos.Add(produto);
                    }

                    // Advance outer loop to end of block
                    row = endRow;
                }
            }

            return produtos;
        }

        private string GetMergedCellValue(ExcelWorksheet worksheet, int row, int col)
        {
            var cell = worksheet.Cells[row, col];
            if (cell.Merge)
            {
                var mergedId = worksheet.MergedCells[row, col];
                // The value of a merged cell is kept in the top-left cell of the merge range
                var address = new ExcelAddress(mergedId);
                return worksheet.Cells[address.Start.Row, address.Start.Column].Text.Trim();
            }
            return cell.Text.Trim();
        }
    }
}
