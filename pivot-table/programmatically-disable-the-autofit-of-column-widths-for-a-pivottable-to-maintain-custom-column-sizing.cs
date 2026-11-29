// Title: How to disable column auto‑fit for an Aspose.Cells PivotTable in C# while preserving custom column widths
// Common Searches: Aspose.Cells C# how to prevent pivot table column auto fit on data refresh | disable AutofitColumnWidthOnUpdate property for a PivotTable in Aspose.Cells .NET | keep custom column widths after refreshing an Aspose.Cells pivot table | set fixed column width before creating a pivot table with Aspose.Cells C# | Aspose.Cells pivot table preserve column sizing when updating source data
// Tags: Aspose.Cells pivot column width management | C# set worksheet column width Excel | Aspose.Cells pivot table refresh without column resizing | custom column sizing for Excel pivot using Aspose | prevent column auto‑fit in Aspose.Cells pivot

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDemo
{
    // The example creates a workbook, populates it with sample data, adds a PivotTable, sets fixed column widths on the worksheet, disables the PivotTable's AutofitColumnWidthOnUpdate property to keep those widths unchanged on refresh, recalculates the pivot, and saves the file as PivotTable_NoAutoFit.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -------------------------------------------------
            // Populate sample data for the pivot table
            // -------------------------------------------------
            // Header row
            cells["A1"].PutValue("Fruit");
            cells["B1"].PutValue("Year");
            cells["C1"].PutValue("Amount");

            // Data rows
            string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry" };
            int[] years = { 2020, 2021 };
            int[,] amounts = {
                { 50, 90 },
                { 60, 100 },
                { 70, 110 },
                { 80, 120 }
            };

            int row = 1;
            for (int i = 0; i < fruits.Length; i++)
            {
                for (int j = 0; j < years.Length; j++)
                {
                    cells[row, 0].PutValue(fruits[i]);          // Fruit
                    cells[row, 1].PutValue(years[j]);           // Year
                    cells[row, 2].PutValue(amounts[i, j]);      // Amount
                    row++;
                }
            }

            // -------------------------------------------------
            // Create the pivot table
            // -------------------------------------------------
            PivotTableCollection pivots = sheet.PivotTables;
            // Data range: A1:C9 (adjust if you change data size)
            int pivotIndex = pivots.Add("=Sheet1!A1:C9", "A12", "FruitPivot");
            PivotTable pivot = pivots[pivotIndex];

            // Add fields to the pivot table
            pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
            pivot.AddFieldToArea(PivotFieldType.Column, "Year");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

            // -------------------------------------------------
            // Set custom column widths BEFORE disabling autofit
            // -------------------------------------------------
            // For demonstration, set a fixed width for the first three columns
            sheet.Cells.SetColumnWidth(0, 20); // Column A
            sheet.Cells.SetColumnWidth(1, 15); // Column B
            sheet.Cells.SetColumnWidth(2, 25); // Column C

            // -------------------------------------------------
            // Disable auto‑fit of column widths on pivot update
            // -------------------------------------------------
            // This property ensures that when the pivot table is refreshed,
            // the column widths we set above remain unchanged.
            pivot.AutofitColumnWidthOnUpdate = false;

            // -------------------------------------------------
            // Refresh and calculate the pivot table
            // -------------------------------------------------
            pivot.RefreshData();
            pivot.CalculateData();

            // -------------------------------------------------
            // Save the workbook
            // -------------------------------------------------
            string outputPath = "PivotTable_NoAutoFit.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'.");
            Console.WriteLine("Pivot table column auto‑fit has been disabled; custom column widths are preserved.");
        }
    }
}
