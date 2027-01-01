// Title: Hide column grand totals in an Aspose.Cells PivotTable using C#
// Common Searches: Aspose.Cells C# hide column grand totals in pivot table | Set ShowColumnGrandTotals to false in Aspose.Cells PivotTable | C# code to disable column grand totals for Excel pivot using Aspose | How to remove column grand total row in Aspose.Cells generated pivot | Aspose.Cells PivotTable configuration without column grand totals | Programmatically turn off column grand totals in Excel pivot via Aspose.Cells
// Tags: Aspose.Cells ShowColumnGrandTotals property | C# pivot table column grand totals suppression | Excel pivot grand totals control with Aspose.Cells | disable column grand totals Aspose.Cells API | pivot table column totals setting C# Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableGrandTotalsDemo
{
    // The example creates a workbook, populates product, region, and sales data, adds a PivotTable, assigns Product as rows, Region as columns, and Sales as the data field, then sets ShowColumnGrandTotals to false, refreshes and calculates the pivot, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data for the pivot table
                // Header row
                cells["A1"].Value = "Product";
                cells["B1"].Value = "Region";
                cells["C1"].Value = "Sales";

                // Data rows
                string[] products = { "Apple", "Banana", "Apple", "Banana", "Apple", "Banana" };
                string[] regions  = { "North", "North", "South", "South", "East", "East" };
                double[] sales    = { 1200, 1500, 1100, 1300, 1400, 1600 };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    cells[$"A{row}"].Value = products[i];
                    cells[$"B{row}"].Value = regions[i];
                    cells[$"C{row}"].Value = sales[i];
                }

                // Add a pivot table based on the data range A1:C7
                // Destination top‑left cell for the pivot table is E3
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Configure the pivot table fields
                // Row field: Product
                // Column field: Region
                // Data field: Sales (sum)
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Disable column grand totals
                pivot.ShowColumnGrandTotals = false;

                // Optional: display the current setting in the console
                Console.WriteLine("ShowColumnGrandTotals is set to: " + pivot.ShowColumnGrandTotals);

                // Refresh and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook to a file
                string outputPath = "PivotTable_ShowColumnGrandTotals_False.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
