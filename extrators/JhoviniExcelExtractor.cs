using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using MarciaExtrator.Models;
using OfficeOpenXml;
using OfficeOpenXml.Drawing;

namespace MarciaExtrator.Extrators
{
    public class JhoviniExcelExtractor
    {
        public List<JhoviniProduto> ExtrairProdutos(string excelPath, string imagensDir)
        {
            var produtosGlobais = new List<JhoviniProduto>();

            if (!Directory.Exists(imagensDir))
            {
                Directory.CreateDirectory(imagensDir);
            }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            using (var package = new ExcelPackage(new FileInfo(excelPath)))
            {
                foreach (var sheet in package.Workbook.Worksheets)
                {
                    string sheetName = sheet.Name.Trim();

                    // Map specific parsers to sheets shown in user print
                    if (sheetName.Equals("Namoradeira Chaise Recamier", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairChaise(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Banqueta", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairBanqueta(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Buffets", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairBuffet(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Bancos", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairBancos(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Cabideiros", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairCabideiros(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Cadeiras", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairCadeiras(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Carrinhos", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairCarrinhos(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Dormitórios", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairDormitorios(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Aparadores", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairAparadores(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Espelhos", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairEspelhos(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Móvel Bar", StringComparison.OrdinalIgnoreCase) || sheetName.Equals("Movel Bar", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairMovelBar(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Mesas Centro", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairMesasCentro(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Mesas de Jantar", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairMesasJantar(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Bases Banq Cad e Polt", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairBasesBanq(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Mesas Lateral", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairMesasLateral(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Poltronas", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairPoltronas(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Sofá Table", StringComparison.OrdinalIgnoreCase) || sheetName.Equals("Sofa Table", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairSofaTable(sheet, imagensDir, sheetName));
                    }
                    else if (sheetName.Equals("Puff", StringComparison.OrdinalIgnoreCase))
                    {
                        produtosGlobais.AddRange(ExtrairPuff(sheet, imagensDir, sheetName));
                    }
                    else
                    {
                        Console.WriteLine($"Skipping sheet: {sheetName} for now.");
                    }
                }
            }

            return produtosGlobais;
        }

        private List<JhoviniProduto> ExtrairChaise(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            return ExtrairPoloGenerico(sheet, imagensDir, categoria);
        }

        private List<JhoviniProduto> ExtrairBanqueta(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            return ExtrairPoloGenerico(sheet, imagensDir, categoria);
        }

        private List<JhoviniProduto> ExtrairBancos(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = ExtrairPoloGenerico(sheet, imagensDir, categoria);

            // Now hunt for BANCO BONJOUR
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            for (int r = 1; r <= maxRows; r++)
            {
                string c2 = sheet.Cells[r, 2].Text.Trim();
                if (c2.Contains("BANCO  BONJOUR") || c2.Contains("BANCO BONJOUR"))
                {
                    var p = new JhoviniProduto { Nome = "BANCO BONJOUR", Categoria = categoria };
                    VincularImagem(p, r, imagensPorLinha);
                    produtos.Add(p);

                    // We know it has blocks of Base Aço ...
                    for (int r2 = r; r2 <= r + 15; r2++)
                    {
                        string col5 = sheet.Cells[r2, 5].Text.Trim();
                        if (col5.StartsWith("Base "))
                        {
                            string baseDesc = col5;
                            string med = sheet.Cells[r2 + 1, 3].Text.Replace("Medida:", "").Trim();
                            string refId = sheet.Cells[r2 + 2, 5].Text.Trim();
                            string type = sheet.Cells[r2 + 2, 3].Text.Trim();

                            var v = new JhoviniVariante { Descricao = $"REF {refId} - {baseDesc} - {type}", Medidas = med };

                            // headers in r2+1 cols 6..9
                            var hdrs = new Dictionary<int, string>();
                            for (int c = 6; c <= 9; c++) hdrs[c] = sheet.Cells[r2 + 1, c].Text.Trim();

                            // prices in r2+2 cols 6..9
                            foreach (var kv in hdrs)
                            {
                                string price = sheet.Cells[r2 + 2, kv.Key].Text.Trim();
                                if (price.StartsWith("R$")) v.Precos[kv.Value] = price.Replace("R$ ", "").Trim();
                            }

                            if (v.Precos.Any()) p.Variantes.Add(v);
                        }
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairCabideiros(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            for (int r = 1; r <= maxRows; r++)
            {
                string colC = sheet.Cells[r, 3].Text.Trim();
                if (colC.StartsWith("CABIDEIRO "))
                {
                    var p = new JhoviniProduto { Nome = colC, Categoria = categoria };
                    VincularImagem(p, r, imagensPorLinha);
                    produtos.Add(p);

                    // Find Medida and REF
                    string med = "";
                    for (int r2 = r; r2 <= r + 5; r2++)
                    {
                        string mText = sheet.Cells[r2, 3].Text.Trim();
                        if (mText.StartsWith("Medida"))
                        {
                            med = mText;
                            for (int r3 = r2 + 1; r3 <= r2 + 5; r3++)
                            {
                                string finish = sheet.Cells[r3, 3].Text.Trim();
                                string price = sheet.Cells[r3, 4].Text.Trim();
                                string refId = sheet.Cells[r3, 6].Text.Trim();

                                if (string.IsNullOrWhiteSpace(finish)) break;
                                if (!string.IsNullOrWhiteSpace(price) && price.StartsWith("R$"))
                                {
                                    var v = new JhoviniVariante { Descricao = $"REF {refId} - {finish}", Medidas = med };
                                    v.Precos["Preco Unico"] = price.Replace("R$ ", "").Trim();
                                    p.Variantes.Add(v);
                                }
                            }
                            break;
                        }
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairCadeiras(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            return ExtrairPoloGenerico(sheet, imagensDir, categoria);
        }

        private List<JhoviniProduto> ExtrairCarrinhos(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            for (int r = 1; r <= maxRows; r++)
            {
                string colC = sheet.Cells[r, 3].Text.Trim();
                if (colC.StartsWith("CARRINHO"))
                {
                    var p = new JhoviniProduto { Nome = colC, Categoria = categoria };
                    VincularImagem(p, r, imagensPorLinha);
                    produtos.Add(p);

                    if (colC == "CARRINHO  CATERPILAR" || colC.StartsWith("CARRINHO SERVANT"))
                    {
                        for (int r2 = r + 1; r2 <= r + 15; r2++)
                        {
                            string label = sheet.Cells[r2, 3].Text.Trim();
                            string val = sheet.Cells[r2, 4].Text.Trim();

                            if (string.IsNullOrWhiteSpace(label) && string.IsNullOrWhiteSpace(val)) continue;
                            if (label.StartsWith("CARRINHO") || label.StartsWith("Lâminas")) break;

                            if (label.StartsWith("ESTRUTURA") || label.StartsWith("BASE"))
                            {
                                string refId = val;
                                string med = sheet.Cells[r2 + 1, 4].Text.Trim();

                                for (int r3 = r2 + 2; r3 <= r2 + 6; r3++)
                                {
                                    string finish = sheet.Cells[r3, 3].Text.Trim();
                                    string price = sheet.Cells[r3, 4].Text.Trim();

                                    if (string.IsNullOrWhiteSpace(finish) && string.IsNullOrWhiteSpace(price)) break;
                                    if (price.StartsWith("R$"))
                                    {
                                        var v = new JhoviniVariante { Descricao = $"REF {refId} - {label} - {finish}", Medidas = med };
                                        v.Precos["Preco Unico"] = price.Replace("R$ ", "").Trim();
                                        p.Variantes.Add(v);
                                    }
                                }
                            }
                        }
                    }
                    else if (colC == "CARRINHO KAR")
                    {
                        for (int r2 = r + 1; r2 <= r + 5; r2++)
                        {
                            if (sheet.Cells[r2, 4].Text.Trim() == "REFERÊNCIA")
                            {
                                string refId = sheet.Cells[r2 + 1, 4].Text.Trim();
                                string med = sheet.Cells[r2, 3].Text.Trim();

                                var headers = new Dictionary<int, string>();
                                for (int c = 4; c <= 7; c++) headers[c] = sheet.Cells[r2 + 2, c].Text.Trim();

                                for (int r3 = r2 + 3; r3 <= r2 + 5; r3++)
                                {
                                    string finish = sheet.Cells[r3, 3].Text.Trim();
                                    if (finish.StartsWith("DISPONÍVEL") || string.IsNullOrWhiteSpace(finish)) break;

                                    var v = new JhoviniVariante { Descricao = $"REF {refId} - {finish}", Medidas = med };
                                    foreach (var kv in headers)
                                    {
                                        string price = sheet.Cells[r3, kv.Key].Text.Trim();
                                        if (price.StartsWith("R$")) v.Precos[kv.Value] = price.Replace("R$ ", "").Trim();
                                    }
                                    if (v.Precos.Any()) p.Variantes.Add(v);
                                }
                                break;
                            }
                        }
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairDormitorios(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            for (int r = 1; r <= maxRows; r++)
            {
                string colC = sheet.Cells[r, 3].Text.Trim();
                if ((colC.StartsWith("CÔMODA") && !colC.Equals("CÔMODAS")) || (colC.StartsWith("MESA CABECEIRA") && !colC.Equals("MESAS CABECEIRAS")))
                {
                    var p = new JhoviniProduto { Nome = colC, Categoria = categoria };
                    VincularImagem(p, r, imagensPorLinha);
                    produtos.Add(p);

                    string refId = sheet.Cells[r + 1, 3].Text.Trim().Replace("REF:", "").Replace("REF :", "").Replace("REF ", "").Trim();
                    string med = sheet.Cells[r + 1, 6].Text.Trim();

                    if (string.IsNullOrWhiteSpace(refId) || refId == "DISPONÍVEL")
                    {
                        refId = sheet.Cells[r + 2, 3].Text.Trim().Replace("REF:", "").Replace("REF :", "").Replace("REF ", "").Trim();
                        med = sheet.Cells[r + 2, 6].Text.Trim();
                    }
                    if (string.IsNullOrWhiteSpace(refId) || refId.StartsWith("Medidas"))
                    {
                        refId = "UNKNOWN";
                    }

                    for (int r2 = r + 1; r2 <= r + 8; r2++)
                    {
                        string finish = sheet.Cells[r2, 3].Text.Trim();
                        string price = sheet.Cells[r2, 6].Text.Trim();

                        if (finish.StartsWith("Base aço") || finish.StartsWith("Caixote") || finish.StartsWith("Lâminas Tipo 1:") || finish.StartsWith("STUDIO"))
                        {
                            if (!price.StartsWith("R$")) break;
                        }

                        if (price.StartsWith("R$"))
                        {
                            var v = new JhoviniVariante { Descricao = $"REF {refId} - {finish}", Medidas = med };
                            v.Precos["Preco Unico"] = price.Replace("R$ ", "").Trim();
                            p.Variantes.Add(v);
                        }
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairAparadores(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            for (int r = 1; r <= maxRows; r++)
            {
                string colC = sheet.Cells[r, 3].Text.Trim();
                if (colC.StartsWith("APARADOR"))
                {
                    var p = new JhoviniProduto { Nome = colC, Categoria = categoria };
                    VincularImagem(p, r, imagensPorLinha);
                    produtos.Add(p);

                    // Case 1: Multiple references in row r+2
                    if (sheet.Cells[r + 2, 4].Text.StartsWith("REF"))
                    {
                        for (int block = 0; block < 10; block++)
                        {
                            int baseR = r + 1 + (block * 6);
                            if (baseR > r + 30) break;

                            string blockT = sheet.Cells[baseR, 3].Text.Trim();
                            if (sheet.Cells[baseR + 1, 4].Text.StartsWith("REF"))
                            {
                                var colMap = new Dictionary<int, JhoviniVariante>();
                                for (int c = 4; c <= 10; c++)
                                {
                                    string refId = sheet.Cells[baseR + 1, c].Text.Trim();
                                    string dim = sheet.Cells[baseR + 2, c].Text.Trim();
                                    if (refId.StartsWith("REF"))
                                    {
                                        var v = new JhoviniVariante { Descricao = $"{refId} - {blockT}".Trim(), Medidas = dim };
                                        colMap[c] = v;
                                        p.Variantes.Add(v);
                                    }
                                }
                                for (int pr = baseR + 3; pr <= baseR + 5; pr++)
                                {
                                    string finish = sheet.Cells[pr, 3].Text.Trim();
                                    if (string.IsNullOrWhiteSpace(finish) || finish.StartsWith("Base em") || finish.StartsWith("Lâminas")) break;
                                    foreach (var kv in colMap)
                                    {
                                        string price = sheet.Cells[pr, kv.Key].Text.Trim();
                                        if (price.StartsWith("R$")) kv.Value.Precos[finish] = price.Replace("R$ ", "").Trim();
                                    }
                                }
                            }
                        }
                    }
                    // Case 2: APARADOR KAR (Rodas/Tampo matrix)
                    else if (colC == "APARADOR KAR")
                    {
                        for (int r2 = r + 1; r2 <= r + 15; r2++)
                        {
                            if (sheet.Cells[r2, 4].Text.StartsWith("REF"))
                            {
                                string refId = sheet.Cells[r2, 4].Text.Trim();
                                string dim = sheet.Cells[r2, 3].Text.Trim();

                                var hdrs = new Dictionary<int, string>();
                                for (int c = 4; c <= 7; c++) hdrs[c] = sheet.Cells[r2 + 1, c].Text.Trim();

                                for (int r3 = r2 + 2; r3 <= r2 + 4; r3++)
                                {
                                    string finish = sheet.Cells[r3, 3].Text.Trim();
                                    if (string.IsNullOrWhiteSpace(finish) || finish.StartsWith("DISPONÍVEL")) break;

                                    var v = new JhoviniVariante { Descricao = $"{refId} - {finish}", Medidas = dim };
                                    foreach (var kv in hdrs)
                                    {
                                        string price = sheet.Cells[r3, kv.Key].Text.Trim();
                                        if (price.StartsWith("R$")) v.Precos[kv.Value] = price.Replace("R$ ", "").Trim();
                                    }
                                    if (v.Precos.Any()) p.Variantes.Add(v);
                                }
                            }
                        }
                    }
                    // Case 3: APARADOR LEVE DUPLO
                    else if (sheet.Cells[r, 3].Text.StartsWith("REF"))
                    {
                        string refId = sheet.Cells[r, 3].Text.Trim();
                        var hdrs = new Dictionary<int, string>();
                        for (int c = 4; c <= 8; c += 2)
                        {
                            string hdr = sheet.Cells[r, c].Text.Trim();
                            if (!string.IsNullOrWhiteSpace(hdr)) hdrs[c] = hdr;
                        }

                        for (int r2 = r + 2; r2 <= r + 5; r2++)
                        {
                            string dim = sheet.Cells[r2, 3].Text.Trim();
                            if (string.IsNullOrWhiteSpace(dim) || dim.StartsWith("APARADOR")) break;

                            var v = new JhoviniVariante { Descricao = refId, Medidas = dim };
                            foreach (var kv in hdrs)
                            {
                                string price = sheet.Cells[r2, kv.Key].Text.Trim();
                                if (price.StartsWith("R$")) v.Precos[kv.Value] = price.Replace("R$ ", "").Trim();
                            }
                            if (v.Precos.Any()) p.Variantes.Add(v);
                        }
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairEspelhos(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            for (int r = 1; r <= maxRows; r++)
            {
                string colC = sheet.Cells[r, 3].Text.Trim();
                if (colC.StartsWith("PENTEADEIRA") || colC.StartsWith("ESPELHO") || colC.StartsWith("CARRINHO"))
                {
                    var p = new JhoviniProduto { Nome = colC, Categoria = categoria };
                    VincularImagem(p, r, imagensPorLinha);
                    produtos.Add(p);

                    string refId = sheet.Cells[r + 1, 3].Text.Trim().Replace("REF:", "").Replace("REF :", "").Replace("REF ", "").Trim();
                    string med = sheet.Cells[r + 2, 7].Text.Trim();
                    if (string.IsNullOrWhiteSpace(med)) med = sheet.Cells[r + 1, 7].Text.Trim();

                    for (int r2 = r + 1; r2 <= r + 5; r2++)
                    {
                        string finish = sheet.Cells[r2, 3].Text.Trim();
                        string price = sheet.Cells[r2, 7].Text.Trim();

                        if (finish.StartsWith("Prateleira") || finish.StartsWith("OBS")) break;

                        if (price.StartsWith("R$"))
                        {
                            var v = new JhoviniVariante { Descricao = $"REF {refId} - {finish}", Medidas = med };
                            v.Precos["Preco Unico"] = price.Replace("R$ ", "").Trim();
                            p.Variantes.Add(v);
                        }
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairMovelBar(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            for (int r = 1; r <= maxRows; r++)
            {
                string colB = sheet.Cells[r, 2].Text.Trim();
                string colC = sheet.Cells[r, 3].Text.Trim();
                string name = !string.IsNullOrWhiteSpace(colC) && colC.StartsWith("MÓVEL BAR") ? colC : (!string.IsNullOrWhiteSpace(colB) && colB.StartsWith("MOVEL BAR") ? colB : "");

                if (!string.IsNullOrWhiteSpace(name))
                {
                    var p = new JhoviniProduto { Nome = name, Categoria = categoria };
                    VincularImagem(p, r, imagensPorLinha);
                    produtos.Add(p);

                    if (name.StartsWith("MÓVEL BAR CIRO"))
                    {
                        string refId = sheet.Cells[r + 1, 3].Text.Trim().Replace("REF:", "").Trim();
                        string med = sheet.Cells[r + 2, 9].Text.Trim();

                        for (int r2 = r + 3; r2 <= r + 6; r2++)
                        {
                            string finish = sheet.Cells[r2, 3].Text.Trim();
                            string price = sheet.Cells[r2, 9].Text.Trim();
                            if (string.IsNullOrWhiteSpace(finish) || finish.StartsWith("Móvel Bar")) break;

                            if (price.StartsWith("R$"))
                            {
                                var v = new JhoviniVariante { Descricao = $"{refId} - {finish}", Medidas = med };
                                v.Precos["Preco Unico"] = price.Replace("R$ ", "").Trim();
                                p.Variantes.Add(v);
                            }
                        }
                    }
                    else if (name.StartsWith("MOVEL BAR HARPA"))
                    {
                        for (int r2 = r; r2 <= r + 20; r2++)
                        {
                            string c3 = sheet.Cells[r2, 3].Text.Trim();
                            if (c3.StartsWith("REF"))
                            {
                                string refId = c3;
                                string subDesc = sheet.Cells[r2, 4].Text.Trim();

                                for (int r3 = r2 + 1; r3 <= r2 + 3; r3++)
                                {
                                    string finish = sheet.Cells[r3, 3].Text.Trim();
                                    string price = sheet.Cells[r3, 9].Text.Trim();
                                    if (string.IsNullOrWhiteSpace(finish) || finish.StartsWith("Móvel Bar") || finish.StartsWith("REF")) break;

                                    if (price.StartsWith("R$"))
                                    {
                                        var v = new JhoviniVariante { Descricao = $"{refId} - {subDesc} - {finish}", Medidas = "110x47x80 cm" }; // Note: Defaulting from bottom label
                                        v.Precos["Preco Unico"] = price.Replace("R$ ", "").Trim();
                                        p.Variantes.Add(v);
                                    }
                                }
                            }
                        }
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairMesasCentro(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            for (int r = 1; r <= maxRows; r++)
            {
                string colC = sheet.Cells[r, 3].Text.Trim();
                if (colC.StartsWith("MESA CENTRO"))
                {
                    var p = new JhoviniProduto { Nome = colC, Categoria = categoria };
                    VincularImagem(p, r, imagensPorLinha);
                    produtos.Add(p);

                    // Find "REFERÊNCIAS" blocks
                    for (int r2 = r + 1; r2 <= r + 45; r2++)
                    {
                        string c4 = sheet.Cells[r2, 4].Text.Trim();
                        string c3 = sheet.Cells[r2, 3].Text.Trim();

                        if (c4.Contains("REFERÊNCIAS") || c3.Contains("REFERÊNCIAS"))
                        {
                            var colMap = new Dictionary<int, JhoviniVariante>();
                            string baseName = sheet.Cells[r2 + 1, 3].Text.Trim();

                            for (int c = 4; c <= 10; c++)
                            {
                                string refId = sheet.Cells[r2 + 1, c].Text.Trim();
                                string dim = sheet.Cells[r2 + 2, c].Text.Trim();
                                if (!string.IsNullOrWhiteSpace(refId) && !refId.StartsWith("Medidas"))
                                {
                                    var v = new JhoviniVariante { Descricao = $"REF {refId} - {baseName}".Trim(), Medidas = dim };
                                    colMap[c] = v;
                                    p.Variantes.Add(v);
                                }
                            }

                            for (int r3 = r2 + 3; r3 <= r2 + 8; r3++)
                            {
                                string finish = sheet.Cells[r3, 3].Text.Trim();
                                if (string.IsNullOrWhiteSpace(finish) || finish.StartsWith("LÂMINAS") || finish.StartsWith("REFERÊNCIAS") || finish.StartsWith("BASE")) break;

                                foreach (var kv in colMap)
                                {
                                    string price = sheet.Cells[r3, kv.Key].Text.Trim();
                                    if (price.StartsWith("R$")) kv.Value.Precos[finish] = price.Replace("R$ ", "").Trim();
                                }
                            }
                        }
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairMesasJantar(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            for (int r = 1; r <= maxRows; r++)
            {
                string colC = sheet.Cells[r, 3].Text.Trim();
                if (colC.StartsWith("MESA JANTAR"))
                {
                    var p = new JhoviniProduto { Nome = colC, Categoria = categoria };
                    VincularImagem(p, r, imagensPorLinha);
                    produtos.Add(p);

                    // Tables are split into "BASE" and "PEDRA TAMPO" (Or Tops in MDF)
                    // Part 1: Bases
                    for (int r2 = r + 1; r2 <= r + 15; r2++)
                    {
                        string c3 = sheet.Cells[r2, 3].Text.Trim();
                        if (c3.StartsWith("REF"))
                        {
                            string refId = c3;
                            string dim = sheet.Cells[r2 + 2, 3].Text.Trim();
                            var hdrs = new Dictionary<int, string>();
                            for (int c = 4; c <= 8; c += 2)
                            {
                                string h = sheet.Cells[r2, c].Text.Trim();
                                if (!string.IsNullOrWhiteSpace(h)) hdrs[c] = h;
                            }

                            if (hdrs.Any())
                            {
                                var v = new JhoviniVariante { Descricao = $"{refId} - BASE", Medidas = dim };
                                foreach (var kv in hdrs)
                                {
                                    string price = sheet.Cells[r2 + 2, kv.Key].Text.Trim();
                                    if (price.StartsWith("R$")) v.Precos[kv.Value] = price.Replace("R$ ", "").Trim();
                                }
                                if (v.Precos.Any()) p.Variantes.Add(v);
                            }
                        }
                        if (c3.StartsWith("PEDRA TAMPO") || c3.StartsWith("TAMPO") || c3.StartsWith("MESA COMPLETA")) break; // Reached Tampos
                    }

                    // Part 2: Tampos
                    for (int r2 = r + 1; r2 <= r + 30; r2++)
                    {
                        string c3 = sheet.Cells[r2, 3].Text.Trim();
                        if (c3.StartsWith("TAMPO", StringComparison.OrdinalIgnoreCase) && !c3.Contains("PEDRA"))
                        {
                            var hdrs = new Dictionary<int, string>();
                            for (int c = 4; c <= 10; c++)
                            {
                                string h = sheet.Cells[r2, c].Text.Trim();
                                if (!string.IsNullOrWhiteSpace(h)) hdrs[c] = h;
                            }

                            for (int r3 = r2 + 1; r3 <= r2 + 10; r3++)
                            {
                                string finish = sheet.Cells[r3, 3].Text.Trim();
                                if (string.IsNullOrWhiteSpace(finish) || finish.StartsWith("OBS") || finish.StartsWith("MESA")) break;

                                var v = new JhoviniVariante { Descricao = $"TAMPO - {finish}" };
                                foreach (var kv in hdrs)
                                {
                                    string price = sheet.Cells[r3, kv.Key].Text.Trim();
                                    if (price.StartsWith("R$")) v.Precos[kv.Value] = price.Replace("R$ ", "").Trim();
                                }
                                if (v.Precos.Any()) p.Variantes.Add(v);
                            }
                        }
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairBasesBanq(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            JhoviniProduto curr = null;
            for (int r = 1; r <= maxRows; r++)
            {
                string col1 = sheet.Cells[r, 1].Text.Trim();
                if (col1 == "BLACK" || col1 == "EMY" || col1 == "EWA" || col1 == "EWA LAMINADA")
                {
                    curr = new JhoviniProduto { Nome = col1, Categoria = categoria };
                    VincularImagem(curr, r, imagensPorLinha);
                    produtos.Add(curr);
                }

                if (curr != null)
                {
                    string finish = sheet.Cells[r, 8].Text.Trim();
                    string price = sheet.Cells[r, 13].Text.Trim();
                    if (!string.IsNullOrWhiteSpace(finish) && !string.IsNullOrWhiteSpace(price) && double.TryParse(price, out _))
                    {
                        var v = new JhoviniVariante { Descricao = finish };
                        v.Precos["Preco Unico"] = price;
                        curr.Variantes.Add(v);
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairMesasLateral(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            for (int r = 1; r <= maxRows; r++)
            {
                string colC = sheet.Cells[r, 3].Text.Trim();
                if (colC.StartsWith("MESA LATERAL"))
                {
                    var p = new JhoviniProduto { Nome = colC, Categoria = categoria };
                    VincularImagem(p, r, imagensPorLinha);
                    produtos.Add(p);

                    for (int r2 = r + 1; r2 <= r + 45; r2++)
                    {
                        string c3 = sheet.Cells[r2, 3].Text.Trim();
                        if (c3.StartsWith("REF"))
                        {
                            string refId = c3;
                            string dim = sheet.Cells[r2, 4].Text.Trim();
                            var hdrs = new Dictionary<int, string>();
                            for (int c = 4; c <= 8; c += 2)
                            {
                                string h = sheet.Cells[r2 + 1, c].Text.Trim();
                                if (!string.IsNullOrWhiteSpace(h)) hdrs[c] = h;
                            }

                            for (int r3 = r2 + 2; r3 <= r2 + 15; r3++)
                            {
                                string finish = sheet.Cells[r3, 3].Text.Trim();
                                if (string.IsNullOrWhiteSpace(finish) || finish.StartsWith("REF ") || finish.StartsWith("MESA ")) break;

                                var v = new JhoviniVariante { Descricao = $"{refId} - {finish}", Medidas = dim };
                                foreach (var kv in hdrs)
                                {
                                    string price = sheet.Cells[r3, kv.Key].Text.Trim();
                                    if (price.StartsWith("R$")) v.Precos[kv.Value] = price.Replace("R$ ", "").Trim();
                                }
                                if (v.Precos.Any()) p.Variantes.Add(v);
                            }
                        }
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairPoltronas(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            JhoviniProduto currentProd = null;
            for (int r = 1; r <= maxRows; r++)
            {
                string colB = sheet.Cells[r, 2].Text.Trim();
                string colC = sheet.Cells[r, 3].Text.Trim();

                if (colB.StartsWith("POLTRONA"))
                {
                    currentProd = new JhoviniProduto { Nome = colB, Categoria = categoria };
                    VincularImagem(currentProd, r, imagensPorLinha);
                    produtos.Add(currentProd);
                }

                if (currentProd != null && colC.StartsWith("REF"))
                {
                    string varDesc = $"{colC} - {sheet.Cells[r, 4].Text.Trim()}".Trim();
                    string nextC = sheet.Cells[r + 1, 3].Text.Trim();

                    if (nextC == "REVESTIMENTOS" || nextC.StartsWith("REVESTIMENTO") || nextC.StartsWith("Almofadas"))
                    {
                        int hdrRow = nextC == "REVESTIMENTOS" || nextC.StartsWith("REVESTIMENTO") ? r + 1 : r;
                        var hdrs = new Dictionary<int, string>();
                        for (int c = 4; c <= 15; c++)
                        {
                            string h = sheet.Cells[hdrRow, c].Text.Trim();
                            if (!string.IsNullOrWhiteSpace(h) && (char.IsDigit(h[0]) || h.StartsWith("Couro"))) hdrs[c] = h;
                        }

                        for (int r2 = r + 1; r2 <= r + 10; r2++)
                        {
                            string rowLabel = sheet.Cells[r2, 3].Text.Trim();
                            if (string.IsNullOrWhiteSpace(rowLabel) || rowLabel.StartsWith("REF ") || rowLabel.StartsWith("POLTRONA") || rowLabel.StartsWith("Medidas") || rowLabel.StartsWith("Tec.")) break;
                            if (rowLabel == "REVESTIMENTOS" || rowLabel.StartsWith("REVESTIMENTO")) continue;

                            // We might have a variant per row if rowLabel is specific, else it's just the REF
                            var v = new JhoviniVariante { Descricao = rowLabel.StartsWith("Almofadas") || rowLabel.StartsWith("Corpo ") ? $"{varDesc} - {rowLabel}" : varDesc };
                            foreach (var kv in hdrs)
                            {
                                string price = sheet.Cells[r2, kv.Key].Text.Trim();
                                if (price.StartsWith("R$")) v.Precos[kv.Value] = price.Replace("R$ ", "").Trim();
                            }
                            if (v.Precos.Any()) currentProd.Variantes.Add(v);
                        }
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairSofaTable(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            for (int r = 1; r <= maxRows; r++)
            {
                string colC = sheet.Cells[r, 3].Text.Trim();
                if (colC.StartsWith("SOFÁ TABLE"))
                {
                    var p = new JhoviniProduto { Nome = colC, Categoria = categoria };
                    VincularImagem(p, r, imagensPorLinha);
                    produtos.Add(p);

                    for (int block = 0; block < 10; block++)
                    {
                        int baseR = r + 1 + (block * 15);
                        if (baseR > maxRows) break;

                        if (sheet.Cells[baseR, 4].Text.StartsWith("REF"))
                        {
                            var colMap = new Dictionary<int, JhoviniVariante>();
                            for (int c = 4; c <= 10; c++)
                            {
                                string refId = sheet.Cells[baseR, c].Text.Trim();
                                string dim = sheet.Cells[baseR + 1, c].Text.Trim();
                                if (refId.StartsWith("REF"))
                                {
                                    var v = new JhoviniVariante { Descricao = refId, Medidas = dim };
                                    colMap[c] = v;
                                    p.Variantes.Add(v);
                                }
                            }
                            for (int pr = baseR + 2; pr <= baseR + 10; pr++)
                            {
                                string finish = sheet.Cells[pr, 3].Text.Trim();
                                if (string.IsNullOrWhiteSpace(finish) || finish.StartsWith("Estrutura aço") || finish.StartsWith("Lâminas")) break;
                                foreach (var kv in colMap)
                                {
                                    string price = sheet.Cells[pr, kv.Key].Text.Trim();
                                    if (price.StartsWith("R$")) kv.Value.Precos[finish] = price.Replace("R$ ", "").Trim();
                                }
                            }
                        }
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairPuff(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            JhoviniProduto currentProd = null;
            for (int r = 1; r <= maxRows; r++)
            {
                string colB = sheet.Cells[r, 2].Text.Trim();
                string colC = sheet.Cells[r, 3].Text.Trim();

                if (colB.StartsWith("PUFF"))
                {
                    currentProd = new JhoviniProduto { Nome = colB, Categoria = categoria };
                    VincularImagem(currentProd, r, imagensPorLinha);
                    produtos.Add(currentProd);
                }

                if (currentProd != null && colC.StartsWith("REF"))
                {
                    string varDesc = $"{colC} - {sheet.Cells[r, 4].Text.Trim()}{sheet.Cells[r, 5].Text.Trim()}".Trim();

                    int hdrRow = r + 1;
                    int priceRow = r + 2;

                    var hdrs = new Dictionary<int, string>();
                    for (int c = 4; c <= 15; c++)
                    {
                        string h = sheet.Cells[hdrRow, c].Text.Trim();
                        if (!string.IsNullOrWhiteSpace(h) && (char.IsDigit(h[0]) || h.StartsWith("Couro"))) hdrs[c] = h;
                    }

                    if (hdrs.Any())
                    {
                        var v = new JhoviniVariante { Descricao = varDesc };
                        foreach (var kv in hdrs)
                        {
                            string price = sheet.Cells[priceRow, kv.Key].Text.Trim();
                            if (price.StartsWith("R$")) v.Precos[kv.Value] = price.Replace("R$ ", "").Trim();
                        }
                        if (v.Precos.Any()) currentProd.Variantes.Add(v);
                    }
                }
            }
            return produtos;
        }

        private List<JhoviniProduto> ExtrairPoloGenerico(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            JhoviniProduto currentProd = null;
            int maxRows = sheet.Dimension?.Rows ?? 0;

            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            for (int r = 1; r <= maxRows; r++)
            {
                string colB = sheet.Cells[r, 2].Text.Trim();
                string colC = sheet.Cells[r, 3].Text.Trim();

                // Look for new product name in Col B
                if (!string.IsNullOrWhiteSpace(colB) && !colB.StartsWith("STUDIO") && !colB.Contains("BANQUETAS") && !colB.Contains("NAMORADEIRAS") && colB != "Tiago Curioni")
                {
                    currentProd = new JhoviniProduto { Nome = colB, Categoria = categoria };
                    produtos.Add(currentProd);

                    // Try attach image
                    VincularImagem(currentProd, r, imagensPorLinha);
                }

                if (currentProd == null) continue;

                // Look for Medidas anywhere nearby
                string maybeMedida = colC;
                if (maybeMedida.StartsWith("Medidas", StringComparison.OrdinalIgnoreCase) || maybeMedida.StartsWith("ALTA", StringComparison.OrdinalIgnoreCase) || maybeMedida.StartsWith("MÉDIA", StringComparison.OrdinalIgnoreCase))
                {
                    currentProd.Descricao += maybeMedida + " ";
                }

                // Look for variant block "REF "
                if (colC.StartsWith("REF", StringComparison.OrdinalIgnoreCase))
                {
                    var varDesc = (colC + " " + sheet.Cells[r, 4].Text + " " + sheet.Cells[r, 5].Text).Trim();

                    // What kind of matrix?
                    string nextColC = sheet.Cells[r + 1, 3].Text.Trim();
                    if (nextColC == "REVESTIMENTOS")
                    {
                        var variante = new JhoviniVariante { Descricao = varDesc };
                        // Headers are in r+1, cols 4..20
                        // Prices are in r+2, cols 4..20
                        for (int c = 4; c <= 20; c++)
                        {
                            string header = sheet.Cells[r + 1, c].Text.Trim();
                            string price = sheet.Cells[r + 2, c].Text.Trim();
                            if (!string.IsNullOrWhiteSpace(header) && !string.IsNullOrWhiteSpace(price) && price.StartsWith("R$"))
                            {
                                variante.Precos[header] = price.Replace("R$ ", "").Trim();
                            }
                        }
                        if (variante.Precos.Any()) currentProd.Variantes.Add(variante);
                    }
                    else
                    {
                        // Assume multi-row matrix like Recamier Bonjour
                        // Headers are in r+1, starting from col 5 usually
                        var headers = new Dictionary<int, string>();
                        for (int c = 4; c <= 20; c++)
                        {
                            string h = sheet.Cells[r + 1, c].Text.Trim();
                            if (!string.IsNullOrWhiteSpace(h)) headers[c] = h;
                        }

                        if (headers.Any())
                        {
                            // reading rows below
                            for (int mR = r + 2; mR <= r + 10; mR++)
                            {
                                string rowLabel = sheet.Cells[mR, 3].Text.Trim();
                                if (string.IsNullOrWhiteSpace(rowLabel) || rowLabel.StartsWith("REF")) break; // end of matrix

                                var variante = new JhoviniVariante { Descricao = varDesc + " - " + rowLabel };
                                foreach (var kvp in headers)
                                {
                                    string price = sheet.Cells[mR, kvp.Key].Text.Trim();
                                    if (!string.IsNullOrWhiteSpace(price) && price.StartsWith("R$"))
                                    {
                                        variante.Precos[kvp.Value] = price.Replace("R$ ", "").Trim();
                                    }
                                }
                                if (variante.Precos.Any()) currentProd.Variantes.Add(variante);
                            }
                        }
                    }
                }
            }

            return produtos;
        }

        private List<JhoviniProduto> ExtrairBuffet(ExcelWorksheet sheet, string imagensDir, string categoria)
        {
            var produtos = new List<JhoviniProduto>();
            int maxRows = sheet.Dimension?.Rows ?? 0;
            var imagensPorLinha = ObterImagens(sheet, imagensDir);

            for (int r = 1; r <= maxRows; r++)
            {
                string colD = sheet.Cells[r, 4].Text.Trim();
                // Find "REFERÊNCIAS" marker
                if (colD == "REFERÊNCIAS")
                {
                    // The product name is usually in Row r-1 or r-2, Col C
                    string nome = sheet.Cells[r - 1, 3].Text.Trim();
                    if (string.IsNullOrWhiteSpace(nome) || nome.Contains("PÉS"))
                        nome = sheet.Cells[r - 2, 3].Text.Trim();

                    if (string.IsNullOrWhiteSpace(nome)) nome = "BFF_UNKNOWN";

                    var prod = new JhoviniProduto { Nome = nome, Categoria = categoria };
                    VincularImagem(prod, r - 2, imagensPorLinha);
                    produtos.Add(prod);

                    // Row r+1 has references: 600321, 600322, etc.
                    // Row r+2 has dimensions: 210x48x75, etc.
                    // We map each column to a Variant!
                    var colMap = new Dictionary<int, JhoviniVariante>();
                    for (int c = 4; c <= 20; c++)
                    {
                        string refId = sheet.Cells[r + 1, c].Text.Trim();
                        string dim = sheet.Cells[r + 2, c].Text.Trim();
                        if (!string.IsNullOrWhiteSpace(refId))
                        {
                            var v = new JhoviniVariante { Descricao = $"REF {refId}", Medidas = dim };
                            colMap[c] = v;
                            prod.Variantes.Add(v);
                        }
                    }

                    // Rows r+3 onwards are finish labels and prices
                    for (int mR = r + 3; mR <= r + 15; mR++)
                    {
                        string finishLabel = sheet.Cells[mR, 3].Text.Trim();
                        if (string.IsNullOrWhiteSpace(finishLabel) || finishLabel.StartsWith("Base aço") || finishLabel.StartsWith("LÂMINAS")) break;

                        foreach (var kvp in colMap)
                        {
                            int colIdx = kvp.Key;
                            string price = sheet.Cells[mR, colIdx].Text.Trim();
                            if (!string.IsNullOrWhiteSpace(price) && price.StartsWith("R$"))
                            {
                                kvp.Value.Precos[finishLabel] = price.Replace("R$ ", "").Trim();
                            }
                        }
                    }
                }
            }

            return produtos;
        }

        private Dictionary<int, string> ObterImagens(ExcelWorksheet sheet, string imagensDir)
        {
            var dict = new Dictionary<int, string>();
            if (sheet.Drawings == null) return dict;

            foreach (var drawing in sheet.Drawings)
            {
                if (drawing is ExcelPicture pic && pic.Image != null)
                {
                    int row = pic.From.Row + 1; // 0-indexed to 1-indexed
                    string ext = pic.Image.Type.ToString().ToLower() == "png" ? ".png" : ".jpg";
                    string fileName = $"jhovini_{sheet.Name}_{row}{ext}".Replace(" ", "_");
                    string imgPath = Path.Combine(imagensDir, fileName);

                    try
                    {
                        File.WriteAllBytes(imgPath, pic.Image.ImageBytes);
                        dict[row] = imgPath;
                    }
                    catch { }
                }
            }
            return dict;
        }

        private void VincularImagem(JhoviniProduto prod, int row, Dictionary<int, string> imagensPorLinha)
        {
            // Search around the product row for an image
            for (int i = 0; i <= 3; i++)
            {
                if (imagensPorLinha.TryGetValue(row + i, out string img) || imagensPorLinha.TryGetValue(row - i, out img))
                {
                    prod.ImagemPath = img;
                    return;
                }
            }
        }

        private void DumpSheet(ExcelWorksheet sheet, int maxRows, string filename)
        {
            using (var writer = new StreamWriter(filename))
            {
                writer.WriteLine($"=== SHEET: {sheet.Name} ===");
                int rows = Math.Min(sheet.Dimension?.Rows ?? 0, maxRows);
                int cols = Math.Min(sheet.Dimension?.Columns ?? 0, 20);

                for (int r = 1; r <= rows; r++)
                {
                    var rowVals = new List<string>();
                    for (int c = 1; c <= cols; c++)
                    {
                        var val = sheet.Cells[r, c].Text;
                        if (!string.IsNullOrWhiteSpace(val))
                        {
                            // if it's merged, let's mark it
                            bool isMerged = sheet.Cells[r, c].Merge;
                            string mergeMark = isMerged ? "[M]" : "";
                            rowVals.Add($"C{c}{mergeMark}: '{val}'");
                        }
                    }
                    if (rowVals.Any())
                    {
                        writer.WriteLine($"Row {r:D2}: {string.Join(" | ", rowVals)}");
                    }
                }
            }
        }
    }
}
