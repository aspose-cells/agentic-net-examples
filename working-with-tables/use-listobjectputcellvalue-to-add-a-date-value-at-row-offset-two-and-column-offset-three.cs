using Aspose.Cells;
using Aspose.Cells.Tables;
using System;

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

            // Add a ListObject (table) starting at cell A1 with 5 rows and 5 columns
            int firstRow = 0;      // zero‑based index for row 1
            int firstColumn = 0;   // zero‑based index for column A
            int totalRows = 5;
            int totalColumns = 5;

            // The last row/column indices are inclusive, so add totalRows-1 and totalColumns-1
            int listObjectIndex = sheet.ListObjects.Add(
                firstRow,
                firstColumn,
                firstRow + totalRows - 1,
                firstColumn + totalColumns - 1,
                true);

            ListObject listObject = sheet.ListObjects[listObjectIndex];
            listObject.DisplayName = "MyTable";

            // Define the date value to insert
            DateTime dateValue = new DateTime(2023, 12, 25);

            // Insert the date at row offset 2 and column offset 3 within the ListObject
            int rowOffset = 2;      // third row of the table (zero‑based)
            int columnOffset = 3;   // fourth column of the table (zero‑based)
            listObject.PutCellValue(rowOffset, columnOffset, dateValue);

            // Save the workbook
            workbook.Save("Output.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}