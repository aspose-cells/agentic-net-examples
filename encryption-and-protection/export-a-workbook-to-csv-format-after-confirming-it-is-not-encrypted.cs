// Title: Export a non‑encrypted Excel workbook to CSV with Aspose.Cells for .NET
// Common Searches: how to check if an Excel workbook is encrypted with Aspose.Cells before saving as CSV in C# | export active worksheet to CSV using TxtSaveOptions in Aspose.Cells .NET | C# code to load an Excel file, verify it is not password protected, and convert to CSV with Aspose.Cells | detect encrypted workbook using Workbook.Settings.IsEncrypted property in Aspose.Cells | Aspose.Cells example for saving a non‑password protected workbook as CSV
// Tags: Aspose.Cells workbook encryption detection | Csv export using TxtSaveOptions | Export active sheet to CSV Aspose.Cells | Workbook.Settings.IsEncrypted property | C# Excel to CSV conversion without password

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an Excel workbook, checks the Workbook.Settings.IsEncrypted flag to ensure the file is not password‑protected, and then saves the active worksheet as a CSV file using TxtSaveOptions configured for comma separation and UTF‑8 encoding.
class Program
{
    static void Main(string[] args)
    {
        // Determine input workbook path
        string inputPath;
        if (args.Length >= 1)
        {
            inputPath = args[0];
        }
        else
        {
            Console.Write("Enter the full path of the workbook to export: ");
            inputPath = (Console.ReadLine() ?? string.Empty).Trim();
        }

        // Validate input file existence
        if (string.IsNullOrEmpty(inputPath) || !File.Exists(inputPath))
        {
            Console.WriteLine("Error: The specified workbook file does not exist.");
            return;
        }

        // Load the workbook (no password supplied)
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook: {ex.Message}");
            return;
        }

        // Verify that the workbook is not encrypted using WorkbookSettings
        if (workbook.Settings.IsEncrypted)
        {
            Console.WriteLine("The workbook is encrypted. Export to CSV cannot proceed without a password.");
            return;
        }

        // Determine output CSV path
        string outputPath;
        if (args.Length >= 2)
        {
            outputPath = args[1];
        }
        else
        {
            // Replace original extension with .csv
            outputPath = Path.ChangeExtension(inputPath, ".csv");
        }

        // Configure CSV (text) save options
        TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
        {
            Separator = ',',                     // Use comma as delimiter
            Encoding = System.Text.Encoding.UTF8,
            ExportAllSheets = false,             // Export only the active sheet
            ExportQuotePrefix = false,
            KeepSeparatorsForBlankRow = false
        };

        // Perform the export
        try
        {
            workbook.Save(outputPath, saveOptions);
            Console.WriteLine($"Workbook successfully exported to CSV: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving CSV file: {ex.Message}");
        }
    }
}
