// Title: Delete a ListObject column and clear its formula using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# remove a table column and its formulas | how to delete ListObject column and update dependent formulas in .NET | C# example for removing Excel table column with Aspose.Cells and recalculating workbook | clear column formula after removing ListObject column using Aspose.Cells | Aspose.Cells remove Total column from Excel table programmatically
// Tags: Aspose.Cells ListObject column deletion | remove column formula Aspose.Cells C# | recalculate workbook after table column removal | Excel table column removal Aspose.Cells | clear formula cells after ListObject column delete

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsRemoveColumnDemo
{
    // The example creates a workbook, populates an Excel table (ListObject) with Item, Qty, Price, and Total columns, assigns a formula "=B2*C2" to the Total column, calculates the workbook, then programmatically finds and removes the Total column from the ListObject. After removal, the workbook is recalculated to update any dependent formulas, and the code verifies that the former formula cell is empty before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate header row and some sample data
                // -----------------------------------------------------------------
                // Header: Item | Qty | Price | Total
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Qty");
                cells["C1"].PutValue("Price");
                cells["D1"].PutValue("Total");

                // Sample data (rows 2..5)
                string[] items = { "Apple", "Banana", "Orange", "Grape" };
                int[] qty = { 10, 5, 8, 12 };
                double[] price = { 0.5, 0.3, 0.6, 0.8 };

                for (int i = 0; i < items.Length; i++)
                {
                    int row = i + 2; // Excel rows are 1‑based; data starts at row 2
                    cells[$"A{row}"].PutValue(items[i]);
                    cells[$"B{row}"].PutValue(qty[i]);
                    cells[$"C{row}"].PutValue(price[i]);
                }

                // -----------------------------------------------------------------
                // 3. Create a ListObject (table) that covers the data range
                // -----------------------------------------------------------------
                // Table range: from A1 to D5 (header + 4 data rows)
                int tableIndex = sheet.ListObjects.Add(0, 0, items.Length + 1, 3, true);
                ListObject table = sheet.ListObjects[tableIndex];
                table.DisplayName = "Products";
                table.ShowTotals = false; // not needed for this demo

                // -----------------------------------------------------------------
                // 4. Assign a column formula to the "Total" column (index 3)
                // -----------------------------------------------------------------
                // The formula will be applied to every row of the column automatically.
                // Using relative references so that each row calculates Qty * Price.
                ListColumn totalColumn = table.ListColumns["Total"];
                totalColumn.Formula = "=B2*C2"; // Row 2 is the first data row; Aspose will adjust for other rows.

                // Force calculation so that the formula values are materialised.
                workbook.CalculateFormula();

                Console.WriteLine("Before column removal:");
                PrintTableData(sheet, table);

                // -----------------------------------------------------------------
                // 5. Remove the "Total" column from the ListObject
                // -----------------------------------------------------------------
                // Find the zero‑based index of the column to remove.
                int totalColumnIndex = -1;
                for (int i = 0; i < table.ListColumns.Count; i++)
                {
                    if (table.ListColumns[i].Name == "Total")
                    {
                        totalColumnIndex = i;
                        break;
                    }
                }

                if (totalColumnIndex >= 0)
                {
                    table.ListColumns.RemoveAt(totalColumnIndex);
                }
                else
                {
                    throw new Exception("Total column not found in the table.");
                }

                // Re‑calculate the workbook to ensure any dependent formulas are updated.
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 6. Verify that the formula no longer exists in the worksheet
                // -----------------------------------------------------------------
                Console.WriteLine("\nAfter column removal:");
                PrintTableData(sheet, table);

                // Verify that the cell that previously held the formula is now empty.
                // After removal, the former "Total" column becomes the last column (C).
                Cell checkCell = cells[1, 2]; // Row 2 (index 1), Column C (index 2)
                if (!string.IsNullOrEmpty(checkCell.Formula))
                {
                    throw new Exception($"Unexpected formula found in cell C2 after column removal: {checkCell.Formula}");
                }

                // -----------------------------------------------------------------
                // 7. Save the workbook
                // -----------------------------------------------------------------
                string outFile = "RemovedColumnDemo.xlsx";
                workbook.Save(outFile);
                Console.WriteLine($"\nWorkbook saved to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void PrintTableData(Worksheet sheet, ListObject table)
        {
            Cells cells = sheet.Cells;
            int startRow = table.StartRow;
            int endRow = table.EndRow;
            int startCol = table.StartColumn;
            int endCol = table.EndColumn;

            for (int r = startRow; r <= endRow; r++)
            {
                for (int c = startCol; c <= endCol; c++)
                {
                    Cell cell = cells[r, c];
                    string value = cell.IsFormula ? $"{cell.Formula} (={cell.Value})" : cell.StringValue;
                    Console.Write(value.PadRight(15));
                }
                Console.WriteLine();
            }
        }
    }
}
