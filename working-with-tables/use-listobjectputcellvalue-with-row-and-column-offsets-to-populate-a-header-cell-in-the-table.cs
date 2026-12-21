using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            var workbook = new Workbook();
            var worksheet = workbook.Worksheets[0];

            // Sample data (optional)
            worksheet.Cells["A2"].PutValue(1);
            worksheet.Cells["B2"].PutValue("Alice");
            worksheet.Cells["A3"].PutValue(2);
            worksheet.Cells["B3"].PutValue("Bob");

            // Define the range that will become the table (including header row)
            int firstRow = 0;      // Row index for A1
            int firstColumn = 0;   // Column index for A
            int totalRows = 3;     // Header + 2 data rows
            int totalColumns = 2;  // Two columns: A and B

            // Add a ListObject (table) to the worksheet; the last argument indicates that the table has a header row
            int listObjectIndex = worksheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
            var listObject = worksheet.ListObjects[listObjectIndex];

            // Ensure the header row is visible (default is true)
            listObject.ShowHeaderRow = true;

            // Populate header cells using PutCellValue with row/column offsets
            // Row offset -1 refers to the header row; column offsets start at 0
            listObject.PutCellValue(-1, 0, "ID");   // Header for first column
            listObject.PutCellValue(-1, 1, "Name"); // Header for second column

            // Define output file path
            string outputPath = "output.xlsx";

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}