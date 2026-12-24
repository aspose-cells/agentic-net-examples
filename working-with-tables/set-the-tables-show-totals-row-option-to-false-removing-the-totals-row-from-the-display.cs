using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables; // Required for ListObject, TotalsRowFunction, etc.

namespace AsposeCellsTableTotalsRowDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            string inputPath = "SampleData.xlsx";
            string outputPath = "SampleData_NoTotals.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one with sample data.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Populate sample data (A1:C5).
                    cells["A1"].PutValue("Product");
                    cells["B1"].PutValue("Category");
                    cells["C1"].PutValue("Sales");

                    cells["A2"].PutValue("Apple");
                    cells["B2"].PutValue("Fruit");
                    cells["C2"].PutValue(120);

                    cells["A3"].PutValue("Banana");
                    cells["B3"].PutValue("Fruit");
                    cells["C3"].PutValue(80);

                    cells["A4"].PutValue("Carrot");
                    cells["B4"].PutValue("Vegetable");
                    cells["C4"].PutValue(50);

                    cells["A5"].PutValue("Broccoli");
                    cells["B5"].PutValue("Vegetable");
                    cells["C5"].PutValue(70);

                    // Add a table (ListObject) covering the data range and enable the totals row.
                    // The Add method requires a table name, source range, and a flag indicating whether the range has headers.
                    int tableIndex = sheet.ListObjects.Add("Table1", "A1:C5", true);
                    ListObject table = sheet.ListObjects[tableIndex];
                    table.ShowTotals = true; // Ensure the totals row exists initially.

                    // Optionally set a totals calculation for the Sales column.
                    // This line is omitted because older Aspose.Cells versions may not expose TotalsRowFunction.
                }

                // Locate the first table (ListObject) in the first worksheet.
                Worksheet ws = workbook.Worksheets[0];
                if (ws.ListObjects.Count == 0)
                {
                    Console.WriteLine("No tables found in the worksheet. Exiting.");
                    return;
                }

                ListObject firstTable = ws.ListObjects[0];

                // Hide the totals row.
                firstTable.ShowTotals = false;

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully without totals row: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}