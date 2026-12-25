using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotGrandTotalCustomFormat
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output file
            string outputPath = "PivotGrandTotalCustomFormat.xlsx";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -------------------------------------------------
            // 1. Populate sample data for the pivot table
            // -------------------------------------------------
            // Header row
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Region");
            cells["C1"].PutValue("Sales");

            // Sample data rows
            string[] products = { "Apple", "Banana", "Apple", "Banana", "Apple", "Banana" };
            string[] regions  = { "North", "North", "South", "South", "East", "East" };
            double[] sales    = { 1200, 850, 950, 1100, 1300, 900 };

            for (int i = 0; i < products.Length; i++)
            {
                int row = i + 2; // Data starts at row 2 (A2)
                cells[row, 0].PutValue(products[i]);
                cells[row, 1].PutValue(regions[i]);
                cells[row, 2].PutValue(sales[i]);
            }

            // -------------------------------------------------
            // 2. Create a PivotTable
            // -------------------------------------------------
            // Define the source data range
            string sourceRange = "=Sheet1!A1:C7";

            // Add the pivot table at position D2
            int pivotIndex = sheet.PivotTables.Add(sourceRange, "D2", "SalesPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Add fields to the pivot table
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");
            pivot.AddFieldToArea(PivotFieldType.Column, "Region");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Show row grand totals (the row we want to format)
            pivot.RowGrand = true; // Enables the grand total row

            // Optional: apply a built‑in style for better visual appearance
            pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

            // Refresh and calculate the pivot data
            pivot.RefreshData();
            pivot.CalculateData();

            // -------------------------------------------------
            // 3. Apply a custom number format to the grand total row
            // -------------------------------------------------
            // The grand total row is located immediately after the data body range
            CellArea dataBody = pivot.DataBodyRange; // Range that contains the data area (excluding totals)
            int grandTotalRow = dataBody.EndRow + 1; // Row index of the grand total row

            // Determine the columns that belong to the data area (the numeric columns)
            int firstDataCol = dataBody.StartColumn;
            int lastDataCol  = dataBody.EndColumn;

            // Create a style with a custom number format (e.g., currency with two decimals)
            Style customStyle = workbook.CreateStyle();
            customStyle.Custom = "$#,##0.00";

            // Apply the style to each cell in the grand total row that holds numeric values
            for (int col = firstDataCol; col <= lastDataCol; col++)
            {
                // The grand total row may also contain a label cell (first column). 
                // Apply the style only to numeric cells (skip the label column if desired).
                if (col > firstDataCol) // Assuming the first column is the label
                {
                    Cell grandCell = cells[grandTotalRow, col];
                    grandCell.SetStyle(customStyle);
                }
            }

            // -------------------------------------------------
            // 4. Save the workbook
            // -------------------------------------------------
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook: " + ex.Message);
            }
        }
    }
}