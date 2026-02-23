using System;
using System.IO;
using OfficeOpenXml;

namespace MarciaExtrator
{
    class JhoviniSniffer
    {
        static void Main(string[] args)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            string excelPath = @"c:\Users\vinic\OneDrive\Documentos\Github\MarciaExtrator\pdfs\TABELA OFICIAL PREMIUM JHOVINI 2025 (1).xlsx";

            using (var package = new ExcelPackage(new FileInfo(excelPath)))
            {
                using (var writer = new StreamWriter("jhovini_sheets.txt"))
                {
                    writer.WriteLine("=== JHOVINI EXCEL SHEETS ===");
                    foreach (var worksheet in package.Workbook.Worksheets)
                    {
                        writer.WriteLine($"- Sheet Name: '{worksheet.Name}', Index: {worksheet.Index}");
                    }
                }
            }
            Console.WriteLine("Dumper completed. Check jhovini_sheets.txt");
        }
    }
}
