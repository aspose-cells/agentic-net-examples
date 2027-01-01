using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables; // Required for ListObject

class Program
{
    static void Main()
    {
        try
        {
            // Paths for input and output files
            string inputPath = "TableData.xlsx";
            string outputPath = "TableData_InsertedRow.xlsx";

            Workbook workbook;

            // Load an existing workbook if it exists; otherwise create a sample workbook with a table
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                // Create a new workbook and add sample data
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Sheet1";

                // Header row
                ws.Cells["A1"].PutValue("ID");
                ws.Cells["B1"].PutValue("Name");

                // Sample data rows
                ws.Cells["A2"].PutValue(1);
                ws.Cells["B2"].PutValue("Alice");
                ws.Cells["A3"].PutValue(2);
                ws.Cells["B3"].PutValue("Bob");

                // Create a table (ListObject) covering the range A1:B3
                int tableIdx = ws.ListObjects.Add(0, 0, 2, 1, true);
                ListObject table = ws.ListObjects[tableIdx];
                table.DisplayName = "MyTable";

                // Save the initial workbook so the file exists for subsequent runs
                workbook.Save(inputPath);
            }

            // Access the first worksheet (where the table resides)
            Worksheet worksheet = workbook.Worksheets[0];

            // Retrieve the table by its display name
            ListObject listObject = worksheet.ListObjects["MyTable"];
            if (listObject == null)
            {
                Console.WriteLine("Error: Table named 'MyTable' was not found in the worksheet.");
                return;
            }

            // Determine the index at which to insert the new row (after the last data row of the table)
            int startRow = listObject.DataRange.FirstRow;
            int rowCount = listObject.DataRange.RowCount;
            int insertRowIndex = startRow + rowCount; // zero‑based index where the new row will be placed

            // Insert a new row in the worksheet
            worksheet.Cells.InsertRows(insertRowIndex, 1);

            // Expand the table to include the newly inserted row (hasHeaders = true)
            listObject.Resize(startRow,
                              listObject.DataRange.FirstColumn,
                              rowCount + 1,
                              listObject.DataRange.ColumnCount,
                              true);

            // Copy formatting from the previous row and clear values
            int startCol = listObject.DataRange.FirstColumn;
            int colCount = listObject.DataRange.ColumnCount;
            for (int col = startCol; col < startCol + colCount; col++)
            {
                // Copy style from the row above
                Style srcStyle = worksheet.Cells[insertRowIndex - 1, col].GetStyle();
                worksheet.Cells[insertRowIndex, col].SetStyle(srcStyle);

                // Clear any copied value
                worksheet.Cells[insertRowIndex, col].PutValue(string.Empty);
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"A new row was inserted into the table and formatting was copied. Output saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}