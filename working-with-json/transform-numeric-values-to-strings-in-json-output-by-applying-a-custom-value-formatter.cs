// Title: Export an Excel worksheet range to JSON with numeric values converted to strings using Aspose.Cells for .NET
// Common Searches: how to convert numeric cells to strings before exporting to JSON with Aspose.Cells C# | Aspose.Cells export range to JSON with custom string formatting for numbers | C# Aspose.Cells JsonUtility ExportRangeToJson numeric values as strings | convert Excel numeric values to string in JSON output using Aspose.Cells | Aspose.Cells .NET export worksheet to JSON without IValueFormatter
// Tags: numeric cells to string conversion Aspose.Cells | worksheet range JSON export Aspose.Cells | JsonUtility ExportRangeToJson usage | custom value formatting without IValueFormatter | Aspose.Cells C# JSON serialization example

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;
using Aspose.Cells.Json;

namespace AsposeCellsJsonCustomFormatter
{
    // The sample creates a workbook, fills it with item, quantity, and price data, then iterates through all cells to replace numeric values with their string representations. After conversion, it uses Aspose.Cells' JsonUtility.ExportRangeToJson with default JsonSaveOptions to export the used range to a JSON string, writes the result to ExportedData.json, and prints the JSON content to the console.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");

                // Sample data rows (numeric values that we want to appear as strings in JSON)
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);          // integer
                cells["C2"].PutValue(0.75);        // decimal

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(25);
                cells["C3"].PutValue(0.55);

                cells["A4"].PutValue("Cherry");
                cells["B4"].PutValue(7);
                cells["C4"].PutValue(1.20);

                // -----------------------------------------------------------------
                // 2. Convert all numeric cells to their string representation.
                //    This mimics a custom formatter without requiring IValueFormatter.
                // -----------------------------------------------------------------
                ConvertNumericCellsToString(cells);

                // -----------------------------------------------------------------
                // 3. Define JSON export options.
                // -----------------------------------------------------------------
                JsonSaveOptions jsonOptions = new JsonSaveOptions(); // No PrettyPrint property in current API

                // -----------------------------------------------------------------
                // 4. Export the used range to JSON.
                // -----------------------------------------------------------------
                Aspose.Cells.Range usedRange = cells.MaxDisplayRange; // covers all populated cells
                string jsonResult = JsonUtility.ExportRangeToJson(usedRange, jsonOptions);

                // -----------------------------------------------------------------
                // 5. Write the JSON string to a file and also display it.
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "ExportedData.json");

                // Ensure the directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (string.IsNullOrEmpty(outputDir))
                {
                    outputDir = Directory.GetCurrentDirectory();
                }
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                File.WriteAllText(outputPath, jsonResult);

                Console.WriteLine("JSON export completed successfully.");
                Console.WriteLine("Output file: " + outputPath);
                Console.WriteLine();
                Console.WriteLine("=== JSON Content ===");
                Console.WriteLine(jsonResult);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during JSON export:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="cells">The Cells collection to process.</param>
        private static void ConvertNumericCellsToString(Cells cells)
        {
            try
            {
                foreach (Cell cell in cells)
                {
                    if (cell.Type == CellValueType.IsNumeric && cell.Value != null)
                    {
                        string stringValue = cell.Value.ToString();
                        cell.PutValue(stringValue);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while converting numeric cells to strings: " + ex.Message);
            }
        }
    }
}
