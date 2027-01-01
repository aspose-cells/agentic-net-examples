// Title: Insert a new row into an Aspose.Cells ListObject table and automatically calculate the Total column formula in C#
// Common Searches: C# Aspose.Cells add row to ListObject table and preserve column formulas | How to expand an Excel table range after inserting rows with Aspose.Cells in .NET | Aspose.Cells calculate structured reference formula for new rows in C# | Insert data row into Excel table and recalculate Total column using Aspose.Cells | Resize ListObject after inserting row and trigger formula recalculation in C#
// Tags: Aspose.Cells ListObject row insertion | structured reference formula propagation | resize Excel table after row insert | auto calculate column formula C# | Aspose.Cells workbook calculate formulas

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableRowInsertDemo
{
    // The example creates a workbook, defines a ListObject named SalesTable with a structured formula for the Total column, inserts a new physical row, expands the table to include the row, fills the row with item data, recalculates formulas so the Total value is computed automatically, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------
                // 1. Prepare sample data
                // -----------------------------
                // Header row
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("UnitPrice");
                sheet.Cells["D1"].PutValue("Total"); // This column will hold a formula

                // Sample data rows
                string[] items = { "Apple", "Banana", "Orange" };
                int[] quantities = { 10, 20, 15 };
                double[] unitPrices = { 0.5, 0.3, 0.4 };

                for (int i = 0; i < items.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    sheet.Cells[row, 0].PutValue(items[i]);          // Item
                    sheet.Cells[row, 1].PutValue(quantities[i]);    // Quantity
                    sheet.Cells[row, 2].PutValue(unitPrices[i]);   // UnitPrice
                }

                // -----------------------------
                // 2. Create a table (ListObject) that includes the data
                // -----------------------------
                // Table range: from A1 to D4 (header + 3 data rows)
                int firstRow = 0;
                int firstColumn = 0;
                int totalRows = items.Length + 1; // +1 for header
                int totalColumns = 4; // A-D

                int tableIdx = sheet.ListObjects.Add(firstRow, firstColumn, totalRows - 1, totalColumns - 1, true);
                ListObject salesTable = sheet.ListObjects[tableIdx];

                // -----------------------------
                // 3. Define a formula for the "Total" column
                // -----------------------------
                // Use structured reference so the formula propagates automatically
                ListColumn totalColumn = salesTable.ListColumns["Total"];
                totalColumn.Formula = "=[@Quantity]*[@UnitPrice]";

                // -----------------------------
                // 4. Insert a new row into the table
                // -----------------------------
                // Determine the absolute index where the new row should be inserted (after the current data range)
                int insertRowIndex = salesTable.DataRange.FirstRow + salesTable.DataRange.RowCount;

                // Insert a physical row in the worksheet
                sheet.Cells.InsertRows(insertRowIndex, 1);

                // Expand the table to include the newly inserted row (hasHeaders = true)
                salesTable.Resize(
                    salesTable.DataRange.FirstRow,
                    salesTable.DataRange.FirstColumn,
                    salesTable.DataRange.RowCount + 1,
                    salesTable.DataRange.ColumnCount,
                    true);

                // Populate the new row with sample values
                sheet.Cells[insertRowIndex, 0].PutValue("Grapes");   // Item
                sheet.Cells[insertRowIndex, 1].PutValue(25);       // Quantity
                sheet.Cells[insertRowIndex, 2].PutValue(0.6);      // UnitPrice
                // The "Total" column formula will calculate automatically

                // -----------------------------
                // 5. Recalculate formulas to ensure the new Total value is computed
                // -----------------------------
                workbook.CalculateFormula();

                // Retrieve and display the calculated total for the new row
                double calculatedTotal = sheet.Cells[insertRowIndex, 3].DoubleValue;
                Console.WriteLine($"New row inserted at Excel row {insertRowIndex + 1}.");
                Console.WriteLine($"Item: {sheet.Cells[insertRowIndex, 0].StringValue}");
                Console.WriteLine($"Quantity: {sheet.Cells[insertRowIndex, 1].IntValue}");
                Console.WriteLine($"UnitPrice: {sheet.Cells[insertRowIndex, 2].DoubleValue}");
                Console.WriteLine($"Calculated Total (via table formula): {calculatedTotal}");

                // -----------------------------
                // 6. Save the workbook
                // -----------------------------
                string outputPath = "SalesTableDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
