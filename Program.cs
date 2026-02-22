using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Unicode;
using MarciaExtrator.Extrators;

string pdfPath = @"c:\Users\vinic\OneDrive\Documentos\Github\MarciaExtrator\pdfs\TABELA DE PREÇOS ARTESIAN - VAREJO - MARÇO 2023.pdf";
string jsonDirPath = @"c:\Users\vinic\OneDrive\Documentos\Github\MarciaExtrator\jsons";
string imagensDirPath = @"c:\Users\vinic\OneDrive\Documentos\Github\MarciaExtrator\imagens_artesian";

Console.WriteLine("Iniciando análise do PDF Artesian...");
var extractor = new ArtesianPdfExtractor();
var produtos = extractor.ExtrairProdutos(pdfPath, imagensDirPath);

Console.WriteLine($"Extração concluída. Encontrados {produtos.Count} produtos.");

if (!Directory.Exists(jsonDirPath))
{
    Directory.CreateDirectory(jsonDirPath);
}

string jsonFilePath = Path.Combine(jsonDirPath, "artesian_produtos.json");

var options = new JsonSerializerOptions
{
    WriteIndented = true,
    Encoder = JavaScriptEncoder.Create(UnicodeRanges.All) // Preserve accents
};

string jsonString = JsonSerializer.Serialize(produtos, options);
File.WriteAllText(jsonFilePath, jsonString);

Console.WriteLine($"JSON salvo com sucesso em: {jsonFilePath}");
