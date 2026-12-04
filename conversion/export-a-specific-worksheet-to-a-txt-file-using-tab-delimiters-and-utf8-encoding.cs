// Title: Export a single worksheet to a UTF‑8 tab‑delimited TXT file with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export only one worksheet to a tab‑separated text file | How to save an Excel sheet as UTF‑8 tab delimited TXT using Aspose.Cells .NET | Aspose.Cells TxtSaveOptions set separator to tab and encoding to UTF8 | Export active worksheet to .txt with tab delimiter in Aspose.Cells C# | Use command‑line arguments for input and output paths when exporting a sheet with Aspose.Cells
// Tags: worksheet to tab delimited txt Aspose.Cells | TxtSaveOptions tab separator | TxtSaveOptions UTF8 encoding | export single sheet as text C# | active sheet export Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

// The example loads an Excel workbook, selects a specific worksheet as the active sheet, configures TxtSaveOptions with a tab character as the separator and UTF‑8 encoding, disables ExportAllSheets to export only that sheet, and saves the result to a .txt file. It supports optional command‑line paths, validates the input file, and reports success or errors.
class Program
{
    static void Main(string[] args)
    {
        // Default file paths – can be overridden by command‑line arguments
        string inputPath = "input.xlsx";
        string outputPath = "output.txt";

        if (args.Length > 0)
            inputPath = args[0];
        if (args.Length > 1)
            outputPath = args[1];

        // Validate input file existence
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file not found – \"{inputPath}\"");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Choose the worksheet to export.
            // Here we export the first worksheet; change the index or use workbook.Worksheets["SheetName"] as needed.
            Worksheet worksheetToExport = workbook.Worksheets[0];
            workbook.Worksheets.ActiveSheetIndex = worksheetToExport.Index; // Ensure only this sheet is active

            // Configure TXT save options: tab delimiter and UTF‑8 encoding
            TxtSaveOptions saveOptions = new TxtSaveOptions
            {
                Separator = '\t',          // Tab delimiter
                Encoding = Encoding.UTF8,  // UTF‑8 encoding
                ExportAllSheets = false    // Export only the active sheet
            };

            // Perform the export
            workbook.Save(outputPath, saveOptions);

            Console.WriteLine($"Successfully exported worksheet \"{worksheetToExport.Name}\" to \"{outputPath}\" using tab delimiters and UTF‑8 encoding.");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors
            Console.Error.WriteLine($"An exception occurred: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
