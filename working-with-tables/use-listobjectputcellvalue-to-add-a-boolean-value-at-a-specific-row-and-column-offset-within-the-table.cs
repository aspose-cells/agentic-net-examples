// Title: Using ListObject.PutCellValue to write a Boolean value at a specific row and column offset in an Aspose.Cells table (C#)
// Common Searches: Aspose.Cells C# set boolean value in ListObject table with PutCellValue | How to update a table cell by row and column offset using Aspose.Cells | Write false to IsActive column of second data row in Excel table via Aspose.Cells | C# example of ListObject.PutCellValue with zero‑based offsets | Change true/false value in an Aspose.Cells ListObject without referencing cell address
// Tags: listobject boolean cell update | listobject row offset cell write | excel xlsx boolean update | c# asp

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace ListObjectPutBooleanDemo
{
    // The sample creates a workbook, defines a header and two data rows, adds a ListObject covering the range, and then uses ListObject.PutCellValue with zero‑based row and column offsets to change the Boolean value in the 'IsActive' column of the second data row to false before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate header row
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("IsActive");

                // Populate some data rows
                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Alice");
                cells["C2"].PutValue(false);

                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Bob");
                cells["C3"].PutValue(true);

                // Create a ListObject (table) that includes the data above
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, hasHeaders
                int tableIndex = worksheet.ListObjects.Add(0, 0, 2, 2, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                table.DisplayName = "UserTable";

                // Use PutCellValue to set a boolean value at a specific offset
                // Row offset and column offset are zero‑based relative to the data region (excluding header)
                // Example: set the "IsActive" cell of the second data row (row offset = 1) to false
                int targetRowOffset = 1;   // second data row (row index 1 in the data region)
                int targetColumnOffset = 2; // third column in the table (zero‑based)
                bool newValue = false;

                table.PutCellValue(targetRowOffset, targetColumnOffset, newValue);

                // Save the workbook
                string outputPath = "ListObjectPutBooleanDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Boolean value '{newValue}' written to row offset {targetRowOffset}, column offset {targetColumnOffset} in table '{table.DisplayName}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
