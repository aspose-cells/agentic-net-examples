using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some data to define the table range (including header)
            sheet.Cells["A1"].PutValue("ID");
            sheet.Cells["B1"].PutValue("Website");
            sheet.Cells["A2"].PutValue(1);
            sheet.Cells["A3"].PutValue(2);
            sheet.Cells["B2"].PutValue(string.Empty);
            sheet.Cells["B3"].PutValue(string.Empty);

            // Define the range for the ListObject (table) – rows 0‑2, columns 0‑1 (A1:B3)
            int firstRow = 0;      // zero‑based index
            int firstColumn = 0;
            int lastRow = 2;
            int lastColumn = 1;

            // Add the ListObject to the worksheet; the method returns the index of the new table
            int tableIndex = sheet.ListObjects.Add(firstRow, firstColumn, lastRow, lastColumn, true);
            ListObject table = sheet.ListObjects[tableIndex];
            table.DisplayName = "MyTable";

            // Insert a hyperlink into the second data row, second column of the table
            // Inside the table, row index 1 corresponds to the second data row (excluding header)
            int targetRow = 1;      // zero‑based inside the table
            int targetColumn = 1;   // second column (Website)
            string hyperlinkFormula = "=HYPERLINK(\"http://example.com\",\"Example Site\")";

            // Use PutCellValue to set the formula that creates the hyperlink
            table.PutCellValue(targetRow, targetColumn, hyperlinkFormula);

            // Define output file path
            string outputPath = "HyperlinkTable.xlsx";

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