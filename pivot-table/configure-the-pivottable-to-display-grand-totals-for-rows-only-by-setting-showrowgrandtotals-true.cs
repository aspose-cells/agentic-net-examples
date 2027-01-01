// Title: Enable row grand totals while hiding column totals in an Aspose.Cells PivotTable using C#
// Common Searches: Aspose.Cells C# set ShowRowGrandTotals true hide column grand totals | Create a pivot table with row grand totals only using Aspose.Cells in C# | How to disable column grand totals in an Aspose.Cells pivot table | Show row grand totals without column totals Aspose.Cells example | Aspose.Cells pivot table grand total settings C# code sample
// Tags: Aspose.Cells pivot table row grand totals | Aspose.Cells suppress column grand totals | C# configure Aspose.Cells pivot table totals | Aspose.Cells PivotTableStyleMedium9 example | Aspose.Cells add pivot table from range

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDemo
{
    // The C# program creates a workbook, fills it with sample sales data, adds a pivot table on range A1:C7, assigns Product as rows, Region as columns, and Sales as the data field, enables row grand totals, disables column grand totals, applies the PivotTableStyleMedium9 style, refreshes and calculates the pivot data, and saves the result as PivotRowGrandTotals.xlsx.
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
                cells["A2"].Value = "Apple";   cells["B2"].Value = "North"; cells["C2"].Value = 1200;
                cells["A3"].Value = "Apple";   cells["B3"].Value = "South"; cells["C3"].Value = 850;
                cells["A4"].Value = "Banana";  cells["B4"].Value = "North"; cells["C4"].Value = 950;
                cells["A5"].Value = "Banana";  cells["B5"].Value = "South"; cells["C5"].Value = 1100;
                cells["A6"].Value = "Cherry";  cells["B6"].Value = "North"; cells["C6"].Value = 600;
                cells["A7"].Value = "Cherry";  cells["B7"].Value = "South"; cells["C7"].Value = 750;

                // Add a pivot table to the worksheet
                // Source range: A1:C7, Destination top‑left cell: E3, Pivot table name: "SalesPivot"
                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIndex = pivotTables.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
                PivotTable pivot = pivotTables[pivotIndex];

                // Configure the pivot table fields
                // Row field: Product
                // Column field: Region
                // Data field: Sales (default aggregation is Sum)
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Show grand totals for rows only
                pivot.ShowRowGrandTotals = true;      // Enable row grand totals
                pivot.ShowColumnGrandTotals = false;  // Disable column grand totals

                // Optional: Apply a built‑in style for better visual appearance
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook to a file
                string outputPath = "PivotRowGrandTotals.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Pivot table created successfully. File saved as \"{outputPath}\".");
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
