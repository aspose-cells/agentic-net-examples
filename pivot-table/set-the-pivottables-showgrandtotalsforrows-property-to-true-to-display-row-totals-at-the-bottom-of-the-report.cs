// Title: How to enable row grand totals in an Aspose.Cells PivotTable using C#
// Common Searches: Aspose.Cells C# set ShowRowGrandTotals to true for a pivot table | how to display row grand totals at the bottom of an Excel pivot using Aspose.Cells | C# example to hide column grand totals and show row totals in Aspose.Cells pivot | enable row totals in Aspose.Cells pivot table programmatically | Aspose.Cells .NET pivot table grand totals configuration tutorial
// Tags: Aspose.Cells pivot grand totals option | C# configure Excel pivot totals with Aspose | Aspose.Cells hide column totals example | Excel pivot row totals using Aspose.Cells | Aspose.Cells pivot table totals configuration

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDemo
{
    // The example creates a workbook, adds sample sales data, builds a pivot table, enables row grand totals by setting ShowRowGrandTotals to true, hides column grand totals, refreshes and calculates the pivot data, and saves the file as PivotTable_ShowRowGrandTotals.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the pivot table
                // Header row
                sheet.Cells["A1"].Value = "Product";
                sheet.Cells["B1"].Value = "Region";
                sheet.Cells["C1"].Value = "Sales";

                // Data rows
                sheet.Cells["A2"].Value = "Laptop";
                sheet.Cells["B2"].Value = "North";
                sheet.Cells["C2"].Value = 1500;

                sheet.Cells["A3"].Value = "Laptop";
                sheet.Cells["B3"].Value = "South";
                sheet.Cells["C3"].Value = 1200;

                sheet.Cells["A4"].Value = "Phone";
                sheet.Cells["B4"].Value = "North";
                sheet.Cells["C4"].Value = 800;

                sheet.Cells["A5"].Value = "Phone";
                sheet.Cells["B5"].Value = "South";
                sheet.Cells["C5"].Value = 950;

                sheet.Cells["A6"].Value = "Tablet";
                sheet.Cells["B6"].Value = "North";
                sheet.Cells["C6"].Value = 600;

                sheet.Cells["A7"].Value = "Tablet";
                sheet.Cells["B7"].Value = "South";
                sheet.Cells["C7"].Value = 700;

                // Add a pivot table to the worksheet
                // The source range is A1:C7, the destination top‑left cell is E3, and the pivot table name is "SalesPivot"
                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIndex = pivotTables.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
                PivotTable pivot = pivotTables[pivotIndex];

                // Add fields to the pivot table
                // Row field: Product
                // Column field: Region
                // Data field: Sales (default aggregation is Sum)
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // IMPORTANT: Show grand totals for rows (row totals at the bottom)
                pivot.ShowRowGrandTotals = true;

                // Optionally, you can hide column grand totals to focus on row totals
                pivot.ShowColumnGrandTotals = false;

                // Refresh and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook to a file
                string outputPath = "PivotTable_ShowRowGrandTotals.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Pivot table created successfully. File saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
