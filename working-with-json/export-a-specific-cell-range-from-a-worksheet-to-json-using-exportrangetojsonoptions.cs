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
                // Initialize a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data with a header row
                worksheet.Cells["A1"].PutValue("Name");
                worksheet.Cells["B1"].PutValue("Age");
                worksheet.Cells["C1"].PutValue("JoinedDate");

                worksheet.Cells["A2"].PutValue("John Doe");
                worksheet.Cells["B2"].PutValue(28);
                worksheet.Cells["C2"].PutValue(new DateTime(2020, 5, 15));

                worksheet.Cells["A3"].PutValue("Jane Smith");
                worksheet.Cells["B3"].PutValue(34);
                worksheet.Cells["C3"].PutValue(new DateTime(2018, 11, 3));

                // Resolve ambiguity between Aspose.Cells.Range and System.Range
                Aspose.Cells.Range exportRange = worksheet.Cells.CreateRange("A1:C3");

                // Configure export options
                ExportRangeToJsonOptions options = new ExportRangeToJsonOptions
                {
                    HasHeaderRow = true,          // Treat first row as header
                    ExportAsString = false,       // Keep original data types
                    ExportEmptyCells = true,      // Export empty cells as null
                    Indent = "    "               // Four spaces for pretty‑printed JSON
                };

                // Export the range to a JSON string
                string jsonResult = JsonUtility.ExportRangeToJson(exportRange, options);

                // Output the JSON to console
                Console.WriteLine("Exported JSON:");
                Console.WriteLine(jsonResult);

                // Save the JSON to a file in the executable directory
                string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ExportedRange.json");
                File.WriteAllText(outputPath, jsonResult);
                Console.WriteLine($"\nJSON has been saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred while exporting the range to JSON:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}