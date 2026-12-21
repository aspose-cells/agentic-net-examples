// Title: Use Aspose.Cells C# to locate the "Sales" column by header and apply a SUM subtotal grouped by Region
// Common Searches: aspnet cells subtotal sum sales column by header name | c# find column index from header and apply subtotal using Aspose.Cells | how to group rows by region and sum sales with Aspose.Cells Subtotal | Aspose.Cells Subtotal function with dynamic column index | C# example for applying subtotal on Excel sheet using Aspose.Cells
// Tags: Aspose.Cells Subtotal API | dynamic column index lookup Aspose.Cells | group by column subtotal Excel C# | sum aggregation with Cells.Subtotal | Excel workbook generation Aspose.Cells C#

using System;
using Aspose.Cells;

namespace SubtotalDemo
{
    // The sample creates a workbook, fills it with Region, Sales, and Quantity data, programmatically finds the zero‑based index of the "Sales" header, defines the data range, and uses Cells.Subtotal to group by the Region column and sum the Sales column, then saves the file as SubtotalDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -----------------------------------------------------------------
            // 2. Populate sample data.
            //    Row 0 – header row.
            //    Columns: Region | Sales | Quantity
            // -----------------------------------------------------------------
            cells["A1"].PutValue("Region");
            cells["B1"].PutValue("Sales");
            cells["C1"].PutValue("Quantity");

            // Sample data rows
            string[] regions = { "North", "South", "East", "West", "North", "South", "East", "West" };
            double[] sales   = { 1200.5, 850.0, 430.75, 1020.3, 780.0, 660.5, 540.2, 910.0 };
            int[]    qty     = { 12, 8, 5, 10, 7, 6, 4, 9 };

            for (int i = 0; i < regions.Length; i++)
            {
                int row = i + 2; // Data starts at row 2 (index 1)
                cells[$"A{row}"].PutValue(regions[i]);
                cells[$"B{row}"].PutValue(sales[i]);
                cells[$"C{row}"].PutValue(qty[i]);
            }

            // -----------------------------------------------------------------
            // 3. Determine the column index of the header "Sales".
            //    The index is zero‑based (A = 0, B = 1, …).
            // -----------------------------------------------------------------
            int salesColumnIndex = -1;
            int headerRow = 0; // first row (zero‑based)
            int maxColumn = cells.MaxDataColumn; // last column that contains data

            for (int col = 0; col <= maxColumn; col++)
            {
                Cell headerCell = cells[headerRow, col];
                if (headerCell != null && headerCell.Type == CellValueType.IsString)
                {
                    if (string.Equals(headerCell.StringValue, "Sales", StringComparison.OrdinalIgnoreCase))
                    {
                        salesColumnIndex = col;
                        break;
                    }
                }
            }

            if (salesColumnIndex == -1)
            {
                Console.WriteLine("Error: Could not find a column named \"Sales\".");
                return;
            }

            Console.WriteLine($"\"Sales\" column found at index {salesColumnIndex} (Excel column {(char)('A' + salesColumnIndex)}).");

            // -----------------------------------------------------------------
            // 4. Define the area that contains the data (including the header row).
            // -----------------------------------------------------------------
            int firstRow = 0; // include header
            int lastRow = cells.MaxDataRow; // last row with data
            int firstCol = 0;
            int lastCol = maxColumn;

            CellArea dataArea = CellArea.CreateCellArea(firstRow, firstCol, lastRow, lastCol);

            // -----------------------------------------------------------------
            // 5. Apply Subtotal:
            //    - Group by the first column (Region) -> column index 0.
            //    - Use SUM as the aggregation function.
            //    - Subtotal the "Sales" column only.
            // -----------------------------------------------------------------
            int groupByColumnIndex = 0; // Region column
            ConsolidationFunction function = ConsolidationFunction.Sum;
            int[] subtotalColumns = new int[] { salesColumnIndex };

            try
            {
                cells.Subtotal(dataArea, groupByColumnIndex, function, subtotalColumns);
                Console.WriteLine("Subtotal applied successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to apply subtotal: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 6. Save the workbook.
            // -----------------------------------------------------------------
            string outputPath = "SubtotalDemo.xlsx";
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
