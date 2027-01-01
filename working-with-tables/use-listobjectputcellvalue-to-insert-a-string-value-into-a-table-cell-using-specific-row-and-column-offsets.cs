using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace ListObjectPutCellValueDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate header row
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("Name");
                worksheet.Cells["C1"].PutValue("Quantity");

                // Populate some data rows
                worksheet.Cells["A2"].PutValue(1);
                worksheet.Cells["B2"].PutValue("Apple");
                worksheet.Cells["C2"].PutValue(50);

                worksheet.Cells["A3"].PutValue(2);
                worksheet.Cells["B3"].PutValue("Banana");
                worksheet.Cells["C3"].PutValue(30);

                // Add a ListObject (table) that includes the header and data rows
                // Parameters: startRow, startColumn, endRow, endColumn, hasHeaders
                int tableIndex = worksheet.ListObjects.Add(0, 0, 2, 2, true);
                ListObject table = worksheet.ListObjects[tableIndex];

                // Set a display name for clarity (optional)
                table.DisplayName = "ProductTable";

                // Use PutCellValue to insert a string into a specific cell of the table
                // Row offset and column offset are zero‑based relative to the table's data area
                // For example, to change the "Name" of the second data row (row offset = 1, column offset = 1):
                int rowOffset = 1;      // second data row (first data row is offset 0)
                int columnOffset = 1;   // "Name" column (ID=0, Name=1, Quantity=2)
                string newValue = "Updated Banana";

                table.PutCellValue(rowOffset, columnOffset, newValue);

                // Save the workbook to disk
                string outputPath = "ListObjectPutCellValueDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Cell at row offset {rowOffset}, column offset {columnOffset} now contains: \"{newValue}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while executing the demo:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}