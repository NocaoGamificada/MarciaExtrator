using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Unicode;
using MarciaExtrator.Extrators;

string excelPath = @"c:\Users\vinic\OneDrive\Documentos\Github\MarciaExtrator\pdfs\TABELA OFICIAL PREMIUM JHOVINI 2025 (1).xlsx";

Console.WriteLine("Lendo planilhas do Jhovini...");

try
{
    var extractor = new JhoviniExcelExtractor();
    var produtos = extractor.ExtrairProdutos(excelPath, "imagens_jhovini");

    // Convert to JSON
    string jsonDirPath = @"c:\Users\vinic\OneDrive\Documentos\Github\MarciaExtrator\jsons";
    if (!Directory.Exists(jsonDirPath)) Directory.CreateDirectory(jsonDirPath);
    string jsonFilePath = Path.Combine(jsonDirPath, "jhovini_produtos.json");

    var options = new System.Text.Json.JsonSerializerOptions
    {
        WriteIndented = true,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
    };

    string jsonString = System.Text.Json.JsonSerializer.Serialize(produtos, options);
    File.WriteAllText(jsonFilePath, jsonString);

    Console.WriteLine($"Jhovini Extracted {produtos.Count} products.");
}
catch (Exception ex)
{
    Console.WriteLine($"\n\nERROR!!!!!\n{ex.Message}\n{ex.StackTrace}");
    if (ex.InnerException != null)
    {
        Console.WriteLine($"INNER EXCEPTION: {ex.InnerException.Message}");
    }
    Console.WriteLine("\n\n");
}
