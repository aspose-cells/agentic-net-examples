// Title: Add a calculated Amount column with SUM totals to a ListObject table and verify formula propagation using Aspose.Cells for .NET
// Common Searches: how to add a calculated column to a ListObject table in Aspose.Cells C# | enable totals row with SUM for a table column using Aspose.Cells .NET | propagate structured reference formulas when resizing a ListObject in Aspose.Cells | add new data row to an Aspose.Cells table and update totals automatically | use structured references like [@Quantity]*[@UnitPrice] in Aspose.Cells tables
// Tags: Aspose.Cells ListObject calculated column | Aspose.Cells totals row sum calculation | Aspose.Cells table resize add data row | Aspose.Cells structured reference formula | Aspose.Cells formula propagation after resize

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace SalesTableDemo
{
    // The example creates a workbook, fills it with Item, Quantity, and UnitPrice data, and defines a ListObject named SalesTable. It expands the table to add an "Amount" column, inserts a structured reference formula =[ @Quantity]*[ @UnitPrice] for each row, and enables a totals row that sums the Amount column. After calculating formulas, the total is displayed, the table is resized to include a new data row, the new row values are set, the formula is applied to the new row, formulas are recalculated, and the updated total is shown before saving the workbook as SalesTableDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate sample data: Item, Quantity, UnitPrice
            // Header row
            cells[0, 0].PutValue("Item");
            cells[0, 1].PutValue("Quantity");
            cells[0, 2].PutValue("UnitPrice");

            // Data rows
            string[] items = { "Apple", "Banana", "Cherry" };
            int[] quantities = { 10, 20, 15 };
            double[] prices = { 0.5, 0.3, 0.8 };

            for (int i = 0; i < items.Length; i++)
            {
                int row = i + 1; // data starts at row 1 (zero‑based index)
                cells[row, 0].PutValue(items[i]);
                cells[row, 1].PutValue(quantities[i]);
                cells[row, 2].PutValue(prices[i]);
            }

            // Add a ListObject (table) that covers the data range (including header)
            // Parameters: startRow, startColumn, endRow, endColumn, hasHeaders
            ListObjectCollection tables = worksheet.ListObjects;
            int tableIndex = tables.Add(0, 0, items.Length, 2, true);
            ListObject salesTable = tables[tableIndex];
            salesTable.DisplayName = "SalesTable";

            // Add a new column "Amount" that will hold Quantity * UnitPrice per row
            // First, extend the table by one column
            salesTable.Resize(
                salesTable.StartRow,
                salesTable.StartColumn,
                salesTable.EndRow - salesTable.StartRow + 1,
                salesTable.EndColumn - salesTable.StartColumn + 2, // +1 column
                true);

            // Set header for the new column
            int amountColIndex = salesTable.EndColumn - salesTable.StartColumn; // zero‑based within table
            salesTable.PutCellValue(0, amountColIndex, "Amount");

            // Fill the formula for each existing data row: =[Quantity]*[UnitPrice]
            for (int r = 1; r <= items.Length; r++) // row 0 = header
            {
                // Using structured reference to the same row's columns
                string formula = $"=[@Quantity]*[@UnitPrice]";
                salesTable.PutCellFormula(r, amountColIndex, formula);
            }

            // Enable totals row and set SUM for the Amount column
            salesTable.ShowTotals = true;
            // Totals row is automatically the last row of the table
            // Set the TotalsCalculation for the Amount column
            salesTable.ListColumns[amountColIndex].TotalsCalculation = TotalsCalculation.Sum;

            // Calculate formulas so totals are up‑to‑date
            workbook.CalculateFormula();

            // Retrieve and display the total before adding a new row
            int totalRow = salesTable.EndRow; // zero‑based index in worksheet
            double totalBefore = Convert.ToDouble(cells[totalRow, salesTable.EndColumn].Value);
            Console.WriteLine($"Total Amount before adding new row: {totalBefore}");

            // ---- Test propagation ----
            // Add a new data row to the table
            int newDataRowIndex = salesTable.EndRow - 1; // row before the totals row
            int newRowWorksheet = newDataRowIndex + 1;   // worksheet row index for the new data row

            // Resize the table to include one more data row
            salesTable.Resize(
                salesTable.StartRow,
                salesTable.StartColumn,
                salesTable.EndRow - salesTable.StartRow + 2, // +1 data row
                salesTable.EndColumn - salesTable.StartColumn + 1,
                true);

            // Populate the new row values
            cells[newRowWorksheet, salesTable.StartColumn + 0].PutValue("Date");
            cells[newRowWorksheet, salesTable.StartColumn + 1].PutValue(5);      // Quantity
            cells[newRowWorksheet, salesTable.StartColumn + 2].PutValue(1.2);    // UnitPrice

            // The Amount column formula will be automatically propagated because we used PutCellFormula on the column header.
            // However, to ensure the formula exists for the new row, we can set it explicitly:
            salesTable.PutCellFormula(
                newDataRowIndex + 1, // row index within table (including header)
                amountColIndex,
                "=[@Quantity]*[@UnitPrice]");

            // Re‑calculate formulas
            workbook.CalculateFormula();

            // Retrieve and display the total after adding the new row
            double totalAfter = Convert.ToDouble(cells[totalRow + 1, salesTable.EndColumn].Value);
            Console.WriteLine($"Total Amount after adding new row: {totalAfter}");

            // Save the workbook to verify the result manually if needed
            string outputPath = "SalesTableDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
    }
}
