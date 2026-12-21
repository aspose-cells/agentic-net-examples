// Title: Export the active worksheet of an Excel workbook to JSON using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export only the active sheet to a JSON file | How to save a single worksheet as JSON with Aspose.Cells .NET | Aspose.Cells SaveFormat.Json for active worksheet in C# | Create a new workbook with the active sheet and output JSON using Aspose.Cells | Export selected worksheet to JSON without including other sheets Aspose.Cells
// Tags: export active worksheet to JSON Aspose.Cells | Aspose.Cells SaveFormat.Json example C# | single sheet workbook JSON export Aspose.Cells | copy active worksheet to new workbook Aspose.Cells | C# Excel to JSON conversion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorksheetToJson
{
    // The example loads an existing Excel file, retrieves the currently active worksheet, copies it into a new single‑sheet workbook, and saves that workbook as a JSON file using Aspose.Cells' default SaveFormat.Json, with error handling for missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFilePath = "input.xlsx";
            const string outputJsonPath = "active_worksheet.json";

            // Verify that the input file exists.
            if (!File.Exists(inputFilePath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputFilePath}\" was not found.");
                return;
            }

            try
            {
                // Load the source workbook.
                Workbook sourceWorkbook = new Workbook(inputFilePath);

                // Get the active worksheet.
                int activeSheetIndex = sourceWorkbook.Worksheets.ActiveSheetIndex;
                Worksheet activeWorksheet = sourceWorkbook.Worksheets[activeSheetIndex];

                // Create a new workbook containing only the active worksheet.
                Workbook singleSheetWorkbook = new Workbook();
                singleSheetWorkbook.Worksheets.Clear(); // Remove default sheet.

                // Add a copy of the active worksheet by name.
                singleSheetWorkbook.Worksheets.AddCopy(activeWorksheet.Name);

                // Save the new workbook as JSON.
                singleSheetWorkbook.Save(outputJsonPath, SaveFormat.Json);

                Console.WriteLine("Successfully exported the active worksheet to JSON:");
                Console.WriteLine($"  Source file : {Path.GetFullPath(inputFilePath)}");
                Console.WriteLine($"  Worksheet   : \"{activeWorksheet.Name}\" (index {activeSheetIndex})");
                Console.WriteLine($"  JSON output : {Path.GetFullPath(outputJsonPath)}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An exception occurred while exporting to JSON:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
