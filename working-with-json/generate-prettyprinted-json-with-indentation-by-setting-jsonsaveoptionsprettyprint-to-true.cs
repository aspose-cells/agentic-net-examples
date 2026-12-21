// Title: Export a selected Excel range to pretty‑printed JSON using Aspose.Cells ExportRangeToJsonOptions in C#
// Common Searches: C# Aspose.Cells export specific worksheet range to formatted JSON with indentation | How to enable pretty‑print when exporting Excel cells to JSON using Aspose.Cells | Export Excel range A1:C4 to indented JSON string in .NET | Aspose.Cells ExportRangeToJsonOptions example with Indent property in C# | Write Excel data to a pretty‑printed JSON file using Aspose.Cells library
// Tags: ExportRangeToJsonOptions indentation | Excel range to JSON Aspose.Cells | pretty‑printed JSON export C# | Aspose.Cells ExportRangeToJson example | write JSON file from workbook cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace AsposeCellsJsonPrettyPrintDemo
{
    // The sample creates a workbook, fills cells A1:C4 with data, defines that range, configures ExportRangeToJsonOptions (including ExportEmptyCells, HasHeaderRow, and a four‑space Indent) to produce pretty‑printed JSON, exports the range via JsonUtility.ExportRangeToJson, and writes the formatted JSON to the console and a file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header row
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Age");
                sheet.Cells["C1"].PutValue("City");

                // Data rows
                sheet.Cells["A2"].PutValue("John");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["C2"].PutValue("New York");

                sheet.Cells["A3"].PutValue("Alice");
                sheet.Cells["B3"].PutValue(25);
                sheet.Cells["C3"].PutValue("London");

                sheet.Cells["A4"].PutValue("Bob");
                sheet.Cells["B4"].PutValue(40);
                sheet.Cells["C4"].PutValue("Sydney");

                // -----------------------------------------------------------------
                // 2. Define the range that we want to export to JSON (A1:C4)
                // -----------------------------------------------------------------
                Aspose.Cells.Range exportRange = sheet.Cells.CreateRange("A1:C4");

                // -----------------------------------------------------------------
                // 3. Configure JSON export options with pretty‑print (indent) enabled
                // -----------------------------------------------------------------
                ExportRangeToJsonOptions jsonOptions = new ExportRangeToJsonOptions
                {
                    ExportEmptyCells = true,   // Export empty cells as null
                    HasHeaderRow = true,       // First row contains column names
                    Indent = "    "            // Four‑space indentation for pretty printing
                };

                // -----------------------------------------------------------------
                // 4. Export the range to a JSON string using the configured options
                // -----------------------------------------------------------------
                string jsonResult = JsonUtility.ExportRangeToJson(exportRange, jsonOptions);

                // -----------------------------------------------------------------
                // 5. Output the JSON to console and optionally write to a file
                // -----------------------------------------------------------------
                Console.WriteLine("=== Pretty‑Printed JSON Output ===");
                Console.WriteLine(jsonResult);

                string outputPath = Path.Combine(Environment.CurrentDirectory, "ExportedData.json");
                try
                {
                    File.WriteAllText(outputPath, jsonResult);
                    Console.WriteLine($"\nJSON has also been saved to: {outputPath}");
                }
                catch (Exception fileEx)
                {
                    Console.Error.WriteLine("Failed to write JSON to file:");
                    Console.Error.WriteLine(fileEx.Message);
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.Error.WriteLine("An error occurred while exporting JSON:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
