using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsListObjectDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Populate some initial data (including a header row)
                // Header
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Quantity");

                // Sample rows
                for (int i = 2; i <= 6; i++)
                {
                    cells[i - 1, 0].PutValue(i - 1);                 // ID
                    cells[i - 1, 1].PutValue($"Item {i - 1}");      // Name
                    cells[i - 1, 2].PutValue((i - 1) * 10);        // Quantity
                }

                // 3. Determine the dynamic range that currently contains data
                int lastDataRow = cells.MaxDataRow;          // zero‑based index
                int lastDataColumn = cells.MaxDataColumn;    // zero‑based index

                int firstRow = 0;
                int firstColumn = 0;
                int totalRows = lastDataRow - firstRow + 1;
                int totalColumns = lastDataColumn - firstColumn + 1;

                // 4. Create a ListObject (Excel table) from the dynamic range
                ListObjectCollection tables = worksheet.ListObjects;
                int tableIndex = tables.Add(firstRow, firstColumn, totalRows, totalColumns, true);
                ListObject table = tables[tableIndex];

                // Give the table a friendly name and enable the totals row
                table.DisplayName = "ProductsTable";
                table.ShowTotals = true;
                // Set a totals calculation for the Quantity column (index 2)
                table.ListColumns[2].TotalsCalculation = TotalsCalculation.Sum;

                Console.WriteLine($"Created table '{table.DisplayName}' covering range: {table.DataRange.RefersTo}");

                // 5. Demonstrate automatic expansion by adding rows and resizing the table
                for (int i = 0; i < 3; i++)
                {
                    // Determine the next row index after the current table range
                    int newRowIndex = table.EndRow + 1;

                    // Populate the new row
                    cells[newRowIndex, table.StartColumn + 0].PutValue(newRowIndex + 1);               // ID
                    cells[newRowIndex, table.StartColumn + 1].PutValue($"NewItem {newRowIndex + 1}"); // Name
                    cells[newRowIndex, table.StartColumn + 2].PutValue((newRowIndex + 1) * 10);       // Quantity

                    // Resize the table to include the newly added row
                    int newTotalRows = newRowIndex - table.StartRow + 1;
                    table.Resize(table.StartRow, table.StartColumn, newTotalRows, totalColumns, true);
                }

                // Verify that the table has expanded
                Console.WriteLine($"After adding rows, table now covers: {table.DataRange.RefersTo}");

                // Calculate total rows (header + data + totals if shown)
                int totalTableRows = 1 + table.DataRange.RowCount + (table.ShowTotals ? 1 : 0);
                Console.WriteLine($"Total rows in table (including header and totals): {totalTableRows}");

                // 6. Save the workbook to verify the result
                string outputPath = "DynamicListObjectDemo.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error saving workbook:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}