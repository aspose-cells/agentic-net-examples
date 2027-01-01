using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;
using AsposeRange = Aspose.Cells.Range;

namespace ExportTableToJson
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate the worksheet with sample data (including a header row)
                worksheet.Cells["A1"].PutValue("Id");
                worksheet.Cells["B1"].PutValue("Name");
                worksheet.Cells["C1"].PutValue("Age");
                worksheet.Cells["D1"].PutValue("JoinDate");

                worksheet.Cells["A2"].PutValue(1);
                worksheet.Cells["B2"].PutValue("John Doe");
                worksheet.Cells["C2"].PutValue(28);
                worksheet.Cells["D2"].PutValue(new DateTime(2020, 5, 12));

                worksheet.Cells["A3"].PutValue(2);
                worksheet.Cells["B3"].PutValue("Jane Smith");
                worksheet.Cells["C3"].PutValue(34);
                worksheet.Cells["D3"].PutValue(new DateTime(2019, 11, 3));

                worksheet.Cells["A4"].PutValue(3);
                worksheet.Cells["B4"].PutValue("Bob Johnson");
                worksheet.Cells["C4"].PutValue(45);
                worksheet.Cells["D4"].PutValue(new DateTime(2018, 2, 20));

                // 3. Define the range that covers the table (including the header)
                AsposeRange tableRange = worksheet.Cells.CreateRange(0, 0, 4, 4);

                // 4. Configure export options
                ExportRangeToJsonOptions exportOptions = new ExportRangeToJsonOptions
                {
                    HasHeaderRow = true,          // Use column headers as JSON keys
                    ExportEmptyCells = true,      // Export empty cells as null
                    ExportAsString = false,       // Keep native data types
                    Indent = "    "               // Four‑space indentation for readability
                };

                // 5. Export the range to a JSON string
                string jsonResult = JsonUtility.ExportRangeToJson(tableRange, exportOptions);

                // 6. Write the JSON string to a file
                string outputPath = Path.Combine(Environment.CurrentDirectory, "exported_table.json");
                File.WriteAllText(outputPath, jsonResult);

                Console.WriteLine("Table successfully exported to JSON:");
                Console.WriteLine(outputPath);
                Console.WriteLine();
                Console.WriteLine(jsonResult);
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.Error.WriteLine("An error occurred during JSON export:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}