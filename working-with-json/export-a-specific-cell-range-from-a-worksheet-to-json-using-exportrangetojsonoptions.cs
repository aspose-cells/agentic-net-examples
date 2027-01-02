using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace ExportRangeToJsonDemo
{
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

                // Header row
                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Age");
                sheet.Cells["C1"].PutValue("JoinedDate");

                // Data rows
                sheet.Cells["A2"].PutValue("John Doe");
                sheet.Cells["B2"].PutValue(28);
                sheet.Cells["C2"].PutValue(new DateTime(2020, 5, 12));

                sheet.Cells["A3"].PutValue("Alice Smith");
                sheet.Cells["B3"].PutValue(34);
                sheet.Cells["C3"].PutValue(new DateTime(2019, 11, 3));

                sheet.Cells["A4"].PutValue("Bob Johnson");
                sheet.Cells["B4"].PutValue(45);
                sheet.Cells["C4"].PutValue(new DateTime(2018, 2, 20));

                // -----------------------------------------------------------------
                // 2. Define the range you want to export.
                //    In this example we export the whole table (A1:C4).
                // -----------------------------------------------------------------
                // Resolve ambiguity between Aspose.Cells.Range and System.Range
                Aspose.Cells.Range exportRange = sheet.Cells.CreateRange("A1:C4");

                // -----------------------------------------------------------------
                // 3. Configure ExportRangeToJsonOptions.
                // -----------------------------------------------------------------
                ExportRangeToJsonOptions jsonOptions = new ExportRangeToJsonOptions
                {
                    // The first row contains column names.
                    HasHeaderRow = true,

                    // Export values in their native types (not forced to string).
                    ExportAsString = false,

                    // Include empty cells as null (if any).
                    ExportEmptyCells = true,

                    // Indent the output JSON for readability (4 spaces).
                    Indent = "    "
                };

                // -----------------------------------------------------------------
                // 4. Export the range to a JSON string.
                // -----------------------------------------------------------------
                string jsonResult = JsonUtility.ExportRangeToJson(exportRange, jsonOptions);

                // -----------------------------------------------------------------
                // 5. Output the JSON to console and save to a file.
                // -----------------------------------------------------------------
                Console.WriteLine("Exported JSON:");
                Console.WriteLine(jsonResult);

                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "exported_range.json");
                File.WriteAllText(outputPath, jsonResult);
                Console.WriteLine($"\nJSON has been saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Any unexpected errors are written to the console.
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}