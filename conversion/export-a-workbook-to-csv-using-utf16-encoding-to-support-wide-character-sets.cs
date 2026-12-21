// Title: Export an Excel workbook to a UTF‑16 (Unicode) CSV file using Aspose.Cells for .NET in C#
// Common Searches: c# asp.net export excel workbook to csv with utf-16 encoding using aspose.cells | save all worksheets as a single csv file with Unicode (UTF-16) using Aspose.Cells TxtSaveOptions | set csv delimiter and Unicode encoding when converting xlsx to csv in C# Aspose.Cells | asp.net core generate utf-16 csv from excel with aspose.cells | how to use TxtSaveOptions to create a UTF-16 CSV from an Excel file in C#
// Tags: Aspose.Cells UTF-16 CSV conversion | TxtSaveOptions Unicode encoding | export multiple sheets to single CSV | C# set CSV separator comma Aspose.Cells | Unicode CSV output from Excel

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Saving;

// The example loads an existing Excel workbook (or creates a sample one), configures TxtSaveOptions with SaveFormat.Csv, Encoding.Unicode (UTF‑16 LE), a comma separator, and ExportAllSheets enabled, then saves the workbook as a UTF‑16 encoded CSV file.
class Program
{
    static void Main()
    {
        try
        {
            // Define file paths
            string inputPath = "input.xlsx";
            string outputPath = "output_utf16.csv";

            // Create a sample workbook if the input file does not exist
            if (!File.Exists(inputPath))
            {
                CreateSampleWorkbook(inputPath);
                Console.WriteLine($"Sample workbook created at '{inputPath}'.");
            }

            // Load the workbook (ensure the file exists before loading)
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Workbook '{inputPath}' loaded successfully.");

            // Configure CSV save options using TxtSaveOptions
            TxtSaveOptions csvOptions = new TxtSaveOptions(SaveFormat.Csv)
            {
                Encoding = Encoding.Unicode, // UTF‑16 LE
                Separator = ',',               // Use comma as delimiter
                ExportAllSheets = true        // Export all sheets to the CSV
            };

            // Save the workbook as CSV with the specified options
            workbook.Save(outputPath, csvOptions);
            Console.WriteLine($"Workbook exported to CSV with UTF‑16 encoding at '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    /// <param name="filePath">The full path where the workbook will be saved.</param>
    private static void CreateSampleWorkbook(string filePath)
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate cells with various language texts
            ws.Cells["A1"].PutValue("English");
            ws.Cells["B1"].PutValue("中文");          // Chinese
            ws.Cells["C1"].PutValue("العربية");      // Arabic
            ws.Cells["A2"].PutValue("Hello");
            ws.Cells["B2"].PutValue("世界");          // Chinese for "world"
            ws.Cells["C2"].PutValue("مرحبا");        // Arabic for "hello"

            // Save the workbook to the specified path
            wb.Save(filePath);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Failed to create sample workbook:");
            Console.Error.WriteLine(ex.Message);
            throw;
        }
    }
}
