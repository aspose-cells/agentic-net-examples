using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableRowInsert
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "TableWithNewRow.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Populate some initial data (header + two data rows)
                // Header
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Quantity");
                cells["D1"].PutValue("Price");

                // First data row
                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(10);
                cells["D2"].PutValue(0.5);

                // Second data row
                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(20);
                cells["D3"].PutValue(0.3);

                // 3. Convert the range into a ListObject (table)
                // The range includes header + data rows: A1:D3
                int tableIndex = worksheet.ListObjects.Add(0, 0, 2, 3, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                table.DisplayName = "Products";
                table.ShowTotals = true; // optional: show totals row

                // 4. Prepare a dictionary with column name -> value mappings for the new row
                var newRowData = new Dictionary<string, object>
                {
                    { "ID", 3 },
                    { "Name", "Cherry" },
                    { "Quantity", 15 },
                    { "Price", 0.75 }
                };

                // 5. Expand the table by one row (preserve formatting)
                table.Resize(
                    table.StartRow,
                    table.StartColumn,
                    table.EndRow + 1,   // new end row
                    table.EndColumn,
                    true);

                // 6. Determine the row offset for the newly added row.
                // DataRange.RowCount returns the number of data rows (excluding header).
                // The new row is the last data row, so its offset is RowCount - 1 (zero‑based).
                int newRowOffset = table.DataRange.RowCount - 1;

                // 7. Insert values from the dictionary into the appropriate columns
                foreach (var kvp in newRowData)
                {
                    // Find the column offset (zero‑based) that matches the header name
                    int columnOffset = -1;
                    int colIndex = 0;
                    foreach (ListColumn col in table.ListColumns)
                    {
                        if (string.Equals(col.Name, kvp.Key, StringComparison.OrdinalIgnoreCase))
                        {
                            columnOffset = colIndex; // use the loop index as column offset
                            break;
                        }
                        colIndex++;
                    }

                    if (columnOffset == -1)
                    {
                        Console.WriteLine($"Warning: Column \"{kvp.Key}\" not found in the table. Skipping this value.");
                        continue;
                    }

                    // Put the value into the cell at (newRowOffset, columnOffset)
                    table.PutCellValue(newRowOffset, columnOffset, kvp.Value);
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // 8. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" with the new row added.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}