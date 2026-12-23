using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace ExportWorksheetToJson
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and populate a worksheet with sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Id");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Score");

                // Data rows
                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Alice");
                cells["C2"].PutValue(85.5);

                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Bob");
                cells["C3"].PutValue(92.0);

                cells["A4"].PutValue(3);
                cells["B4"].PutValue("Charlie");
                cells["C4"].PutValue(78.0);

                // ------------------------------------------------------------
                // 2. Define the range that represents the table (including header)
                // ------------------------------------------------------------
                // Using CreateRange(startRow, startColumn, totalRows, totalColumns)
                // Rows and columns are zero‑based indexes.
                Aspose.Cells.Range tableRange = cells.CreateRange(0, 0, 4, 3); // A1:C4

                // ------------------------------------------------------------
                // 3. Export the range to JSON using JsonUtility
                // ------------------------------------------------------------
                JsonSaveOptions jsonOptions = new JsonSaveOptions(); // default options preserve column names

                // Export the range directly to a JSON string
                string jsonString = JsonUtility.ExportRangeToJson(tableRange, jsonOptions);

                // ------------------------------------------------------------
                // 4. Output the generated JSON string to console
                // ------------------------------------------------------------
                Console.WriteLine("Exported JSON:");
                Console.WriteLine(jsonString);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}