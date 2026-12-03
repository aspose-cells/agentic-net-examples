// Title: Export a worksheet range to indented, pretty‑printed JSON using Aspose.Cells for .NET (C#)
// Common Searches: how to export a selected Excel range to formatted JSON with Aspose.Cells in C# | Aspose.Cells ExportRangeToJsonOptions example for adding indentation | C# generate readable JSON from a worksheet range using Aspose.Cells | export empty Excel cells as null when converting to JSON with Aspose.Cells | write JSON output file from Excel workbook using Aspose.Cells .NET
// Tags: ExportRangeToJsonOptions indentation setting | Aspose.Cells export range to JSON with header row | C# pretty printed JSON from worksheet data | include null for empty cells in JSON export | write JSON file from Excel workbook using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

// The sample creates a new workbook, fills cells A1:B4 with names and ages, defines a range covering those cells, and configures ExportRangeToJsonOptions to include a header row, export empty cells as null, preserve original data types, and apply four‑space indentation. JsonUtility.ExportRangeToJson generates a formatted JSON string, which is then written to 'ExportedWorkbook.json' and the file path is displayed. Exception handling reports any processing errors.
class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate the worksheet with sample data
            worksheet.Cells["A1"].PutValue("Name");
            worksheet.Cells["B1"].PutValue("Age");
            worksheet.Cells["A2"].PutValue("John");
            worksheet.Cells["B2"].PutValue(30);
            worksheet.Cells["A3"].PutValue("Alice");
            worksheet.Cells["B3"].PutValue(25);
            worksheet.Cells["A4"].PutValue("Bob");
            worksheet.Cells["B4"].PutValue(40);

            // Define the range that contains the data (including header row)
            // Rows: 0‑3 (A1:B4), Columns: 0‑1 (A‑B)
            Aspose.Cells.Range dataRange = worksheet.Cells.CreateRange(0, 0, 4, 2);

            // Configure export options for pretty‑printed JSON
            ExportRangeToJsonOptions exportOptions = new ExportRangeToJsonOptions
            {
                HasHeaderRow = true,          // First row is a header
                ExportEmptyCells = true,      // Export empty cells as null
                ExportAsString = false,       // Keep original data types
                Indent = "    "               // 4 spaces indentation for readability
            };

            // Export the defined range to a JSON string
            string jsonResult = JsonUtility.ExportRangeToJson(dataRange, exportOptions);

            // Write the JSON to a file
            string outputPath = "ExportedWorkbook.json";
            File.WriteAllText(outputPath, jsonResult);

            Console.WriteLine($"Workbook successfully exported to JSON at: {Path.GetFullPath(outputPath)}");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
