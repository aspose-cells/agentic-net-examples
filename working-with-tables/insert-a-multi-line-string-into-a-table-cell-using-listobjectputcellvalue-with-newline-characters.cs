using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate header row
            cells["A1"].PutValue("ID");
            cells["B1"].PutValue("Description");

            // Add a couple of data rows (the table will expand automatically when we write to a new row)
            cells["A2"].PutValue(1);
            cells["A3"].PutValue(2);

            // Create a ListObject (table) that initially covers A1:B3
            // Parameters: startRow, startColumn, endRow, endColumn, hasHeaders
            int tableIndex = sheet.ListObjects.Add(0, 0, 2, 1, true);
            ListObject table = sheet.ListObjects[tableIndex];
            table.DisplayName = "MyTable";

            // Multi‑line string to insert (use Windows line breaks; Aspose.Cells respects \r\n)
            string multiLineText = "First line\r\nSecond line\r\nThird line";

            // Insert the multi‑line text into the cell at row offset 1 (second data row) 
            // and column offset 1 (the "Description" column) of the table
            table.PutCellValue(1, 1, multiLineText);

            // Retrieve the actual cell that was updated
            // Table.StartRow/StartColumn give the top‑left corner of the table (including header)
            int targetRow = table.StartRow + 1;      // data row 2 (zero‑based)
            int targetColumn = table.StartColumn + 1; // "Description" column
            Cell targetCell = cells[targetRow, targetColumn];

            // Enable text wrapping so the newlines are displayed correctly
            Style style = targetCell.GetStyle();
            style.IsTextWrapped = true;
            targetCell.SetStyle(style);

            // Auto‑fit the row height to show all lines
            sheet.AutoFitRow(targetRow);

            // Save the workbook
            string outputPath = "MultiLineTable.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}