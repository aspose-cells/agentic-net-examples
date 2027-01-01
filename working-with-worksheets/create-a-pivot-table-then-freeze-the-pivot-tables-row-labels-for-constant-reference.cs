using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -------------------------
            // Populate sample source data
            // -------------------------
            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Year");
            cells["C1"].PutValue("Amount");

            // Data rows
            string[] categories = { "Fruit", "Vegetable", "Fruit", "Vegetable", "Fruit", "Vegetable" };
            int[] years = { 2020, 2020, 2021, 2021, 2022, 2022 };
            int[] amounts = { 120, 80, 150, 90, 200, 110 };

            for (int i = 0; i < categories.Length; i++)
            {
                cells[i + 2, 0].PutValue(categories[i]); // Column A
                cells[i + 2, 1].PutValue(years[i]);     // Column B
                cells[i + 2, 2].PutValue(amounts[i]);   // Column C
            }

            // -------------------------
            // Create the pivot table
            // -------------------------
            // Define the source data range (including header)
            string sourceRange = "=Sheet1!$A$1:$C$7";

            // Add a pivot table starting at cell A10 (row index 9, column index 0)
            PivotTableCollection pivots = sheet.PivotTables;
            var options = new PivotTableCreateOptions(); // default options

            // The Add method returns a PivotTable object in recent API versions
            PivotTable pivot = pivots.Add(sourceRange, 9, 0, options);

            // Add fields to the pivot table
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Year");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

            // Apply a built‑in style (optional)
            pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

            // Refresh and calculate the pivot data
            pivot.PivotCache.Refresh();   // newer API replaces RefreshData()
            pivot.CalculateData();

            // -------------------------
            // Freeze the pivot table's row labels
            // -------------------------
            // Row labels appear in the first column of the pivot table.
            // FreezePanes(row, column, totalRows, totalColumns) freezes rows above 'row' and columns left of 'column'.
            int pivotStartRow = pivot.RowRange.StartRow;          // zero‑based index of the first pivot row
            int pivotStartColumn = pivot.ColumnRange.StartColumn; // zero‑based index of the first pivot column

            // Freeze rows above the pivot header and columns left of the row‑label column
            sheet.FreezePanes(pivotStartRow, pivotStartColumn + 1, 0, 0);

            // -------------------------
            // Save the workbook
            // -------------------------
            string outFile = "PivotTableWithFrozenRowLabels.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error: " + ex.Message);
        }
    }
}