using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace UpdateNamedRangeAfterTableExpansion
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the workbook (will be created if it does not exist)
                string workbookPath = "TableAndNamedRangeDemo.xlsx";

                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Quantity");
                cells["D1"].PutValue("Price");
                cells["E1"].PutValue("Total");

                // Initial data rows (1‑10)
                for (int row = 1; row <= 10; row++)
                {
                    cells[row, 0].PutValue(row);                                 // ID
                    cells[row, 1].PutValue($"Item {row}");                       // Product
                    cells[row, 2].PutValue(row * 2);                             // Quantity
                    cells[row, 3].PutValue(5.0 + row);                           // Price
                    cells[row, 4].Formula = $"=C{row + 1}*D{row + 1}";          // Total (formula)
                }

                // -----------------------------------------------------------------
                // 2. Add a ListObject (table) that covers the data range
                // -----------------------------------------------------------------
                // Table will include header row (row 0) and data rows 1‑10
                int tableIndex = sheet.ListObjects.Add(0, 0, 10, 4, true);
                ListObject table = sheet.ListObjects[tableIndex];
                table.DisplayName = "SalesTable";                     // Set table name
                table.TableStyleType = TableStyleType.TableStyleMedium2;
                table.ShowTotals = true;
                table.ListColumns[4].TotalsCalculation = TotalsCalculation.Sum; // Sum of Total column

                // -----------------------------------------------------------------
                // 3. Create a named range that points to the whole table (including header & totals)
                // -----------------------------------------------------------------
                int nameIdx = workbook.Worksheets.Names.Add("SalesData");
                Aspose.Cells.Name salesDataName = workbook.Worksheets.Names[nameIdx];
                // Initially refer to the table name (it expands automatically)
                salesDataName.RefersTo = $"={table.DisplayName}";
                Console.WriteLine($"Created named range 'SalesData' referring to: {salesDataName.RefersTo}");

                // -----------------------------------------------------------------
                // 4. Expand the table by adding 5 new rows of data
                // -----------------------------------------------------------------
                int additionalRows = 5;
                int originalLastRow = table.EndRow; // zero‑based index of current last row (including totals if present)
                int newLastRow = originalLastRow + additionalRows;

                // Fill new rows with data
                for (int i = 1; i <= additionalRows; i++)
                {
                    int dataRowIndex = originalLastRow + i; // zero‑based index for Cells collection
                    int excelRow = dataRowIndex + 1;        // Excel row number (1‑based)

                    cells[dataRowIndex, 0].PutValue(excelRow - 1);                     // ID
                    cells[dataRowIndex, 1].PutValue($"NewItem {excelRow - 1}");      // Product
                    cells[dataRowIndex, 2].PutValue((excelRow - 1) * 3);             // Quantity
                    cells[dataRowIndex, 3].PutValue(10.0 + (excelRow - 1));          // Price
                    cells[dataRowIndex, 4].Formula = $"=C{excelRow + 1}*D{excelRow + 1}";
                }

                // Resize the table to include the newly added rows (hasHeaders = true)
                table.Resize(table.StartRow, table.StartColumn, newLastRow, table.EndColumn, true);
                Console.WriteLine($"Table '{table.DisplayName}' resized to rows {table.StartRow}-{table.EndRow}.");

                // -----------------------------------------------------------------
                // 5. Update the named range to reflect the expanded table (static address case)
                // -----------------------------------------------------------------
                string startColName = CellsHelper.ColumnIndexToName(table.StartColumn);
                string endColName   = CellsHelper.ColumnIndexToName(table.EndColumn);
                string newTableAddress = $"${startColName}${table.StartRow + 1}:${endColName}${table.EndRow + 1}";
                salesDataName.RefersTo = $"={newTableAddress}";
                Console.WriteLine($"Named range 'SalesData' updated to refer to: {salesDataName.RefersTo}");

                // -----------------------------------------------------------------
                // 6. Save the workbook
                // -----------------------------------------------------------------
                // Ensure the directory exists before saving
                string directory = Path.GetDirectoryName(Path.GetFullPath(workbookPath));
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{workbookPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}