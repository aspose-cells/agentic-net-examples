using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace AsposeCellsJsonExport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate header row (column names)
                cells["A1"].PutValue("Id");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Price");
                cells["D1"].PutValue("InStock");

                // Populate sample data rows
                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(0.99);
                cells["D2"].PutValue(true);

                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(0.59);
                cells["D3"].PutValue(true);

                cells["A4"].PutValue(3);
                cells["B4"].PutValue("Orange");
                cells["C4"].PutValue(1.29);
                cells["D4"].PutValue(false);

                // Define the range to export (including the header row)
                int firstRow = 0;        // zero‑based index for row 1
                int firstColumn = 0;     // zero‑based index for column A
                int totalRows = 4;       // header + 3 data rows
                int totalColumns = 4;

                // Create the export range
                Aspose.Cells.Range exportRange = sheet.Cells.CreateRange(firstRow, firstColumn, totalRows, totalColumns);

                // Configure JSON export options:
                // - HasHeaderRow = true includes column names as keys.
                // - Indent provides pretty‑print formatting.
                JsonSaveOptions jsonOptions = new JsonSaveOptions
                {
                    HasHeaderRow = true,
                    Indent = "    " // 4 spaces indentation
                };

                // Export the range to a JSON string using the updated API
                string jsonResult = JsonUtility.ExportRangeToJson(exportRange, jsonOptions);

                // Define output file path and ensure the directory exists
                string outputPath = Path.Combine(Environment.CurrentDirectory, "ExportedData.json");
                Directory.CreateDirectory(Path.GetDirectoryName(outputPath));

                // Write JSON to file
                File.WriteAllText(outputPath, jsonResult);

                Console.WriteLine("JSON export completed successfully.");
                Console.WriteLine($"Output file: {outputPath}");
                Console.WriteLine("Sample JSON output:");
                Console.WriteLine(jsonResult);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during JSON export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}