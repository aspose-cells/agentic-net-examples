using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableTotalDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Define header titles
            cells[0, 0].PutValue("Item");
            cells[0, 1].PutValue("Quantity");

            // Populate sample data (5 rows)
            int dataRowCount = 5;
            for (int i = 0; i < dataRowCount; i++)
            {
                cells[i + 1, 0].PutValue($"Product {i + 1}");
                cells[i + 1, 1].PutValue((i + 1) * 10); // Quantity: 10,20,...,50
            }

            // Create a ListObject (table) that includes header and data rows
            // Parameters: startRow, startColumn, endRow, endColumn, hasHeaders
            int tableIndex = worksheet.ListObjects.Add(0, 0, dataRowCount, 1, true);
            ListObject table = worksheet.ListObjects[tableIndex];
            table.DisplayName = "SalesTable";

            // Enable the totals row
            table.ShowTotals = true;

            // Calculate the sum of the "Quantity" column manually
            double totalQuantity = 0;
            for (int r = 1; r <= dataRowCount; r++) // data rows start at index 1 (after header)
            {
                totalQuantity += cells[r, 1].DoubleValue;
            }

            // Determine the row offset for the totals row.
            // Offset 0 = header row, offset 1 = first data row, ….
            // Totals row is placed after all data rows.
            int totalsRowOffset = table.DataRange.RowCount + 1; // header + data rows + 1

            // Insert a label in the first column of the totals row
            // Use the overload that marks the cell as a totals‑row label.
            table.PutCellValue(totalsRowOffset, 0, "Total", true);

            // Insert the calculated total value in the second column of the totals row
            table.PutCellValue(totalsRowOffset, 1, totalQuantity);

            // Optional: Apply a simple style to make the totals row stand out
            Style totalStyle = workbook.CreateStyle();
            totalStyle.Font.IsBold = true;
            totalStyle.ForegroundColor = System.Drawing.Color.LightYellow;
            totalStyle.Pattern = BackgroundType.Solid;
            table.PutCellValue(totalsRowOffset, 0, "Total", true); // re‑apply label with style flag
            table.PutCellValue(totalsRowOffset, 1, totalQuantity);
            // Apply the style to the entire totals row
            for (int c = 0; c <= table.EndColumn - table.StartColumn; c++)
            {
                table.PutCellValue(totalsRowOffset, c, cells[table.StartRow + totalsRowOffset, table.StartColumn + c].Value);
                cells[table.StartRow + totalsRowOffset, table.StartColumn + c].SetStyle(totalStyle);
            }

            // Save the workbook
            string outputPath = "TableWithCalculatedTotal.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'. Total Quantity = {totalQuantity}");
        }
    }
}