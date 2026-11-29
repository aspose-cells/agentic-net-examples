// Title: Enable row grand totals and hide column grand totals in an Aspose.Cells PivotTable using C#
// Common Searches: Aspose.Cells C# how to show only row grand totals in a pivot table | set ShowRowGrandTotals true and ShowColumnGrandTotals false in Aspose.Cells | C# code to display row totals without column totals in Excel pivot using Aspose | configure pivot table grand total visibility with Aspose.Cells API | disable column grand totals in Aspose.Cells pivot table programmatically
// Tags: Aspose.Cells pivot row grand totals | Aspose.Cells hide column grand totals | C# pivot table total visibility | Aspose.Cells ShowRowGrandTotals property | Excel pivot grand total configuration .NET | Aspose.Cells pivot table settings C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotShowRowGrandTotalsDemo
{
    // The example creates a workbook, adds sample product, region, and sales data, builds a pivot table, assigns Product to rows, Region to columns, and Sales as the data field, then enables row grand totals while disabling column grand totals, refreshes and calculates the pivot, and saves the file as PivotShowRowGrandTotals.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data for the pivot table
            cells["A1"].Value = "Product";
            cells["B1"].Value = "Region";
            cells["C1"].Value = "Sales";

            cells["A2"].Value = "Product A";
            cells["B2"].Value = "North";
            cells["C2"].Value = 1000;

            cells["A3"].Value = "Product B";
            cells["B3"].Value = "South";
            cells["C3"].Value = 1500;

            cells["A4"].Value = "Product A";
            cells["B4"].Value = "South";
            cells["C4"].Value = 2000;

            cells["A5"].Value = "Product B";
            cells["B5"].Value = "North";
            cells["C5"].Value = 1200;

            // Add a pivot table to the worksheet
            PivotTableCollection pivotTables = sheet.PivotTables;
            // The source range is A1:C5, the destination top‑left cell is E3, and the pivot table name is "PivotTable1"
            int pivotIndex = pivotTables.Add("=Sheet1!A1:C5", "E3", "PivotTable1");
            PivotTable pivot = pivotTables[pivotIndex];

            // Configure the pivot table fields
            // Row field: Product
            // Column field: Region
            // Data field: Sales (sum)
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");
            pivot.AddFieldToArea(PivotFieldType.Column, "Region");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Show grand totals for rows only
            pivot.ShowRowGrandTotals = true;      // Enable row grand totals
            pivot.ShowColumnGrandTotals = false; // Disable column grand totals

            // Refresh and calculate the pivot data
            pivot.RefreshData();
            pivot.CalculateData();

            // Save the workbook
            string outputPath = "PivotShowRowGrandTotals.xlsx";
            workbook.Save(outputPath);

            Console.WriteLine($"Pivot table created and saved to \"{outputPath}\".");
        }
    }
}
