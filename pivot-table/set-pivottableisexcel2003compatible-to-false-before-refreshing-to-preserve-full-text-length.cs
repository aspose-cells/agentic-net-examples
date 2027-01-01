// Title: How to disable Excel 2003 compatibility for a PivotTable in Aspose.Cells for .NET to retain long text values
// Common Searches: Aspose.Cells set PivotTable.IsExcel2003Compatible false C# example | preserve long description in Excel pivot table using Aspose.Cells | disable Excel 2003 mode for pivot cache in .NET | keep full text length in Aspose.Cells pivot table after refresh | Aspose.Cells pivot table long text truncation workaround
// Tags: Aspose.Cells pivot table Excel2003 compatibility | disable Excel2003 compatibility for pivot cache | preserve long text values in pivot data | PivotTable.IsExcel2003Compatible C# usage | refresh and calculate pivot after compatibility change

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableExcel2003CompatibilityDemo
{
    // The example creates a workbook, adds sample data, builds a pivot table, disables Excel 2003 compatibility by setting PivotTable.IsExcel2003Compatible to false, refreshes and calculates the pivot, and saves the file, ensuring that long text values are not truncated.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet and give it a meaningful name
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Populate header row
                dataSheet.Cells["A1"].Value = "Product";
                dataSheet.Cells["B1"].Value = "Description";
                dataSheet.Cells["C1"].Value = "Status";
                dataSheet.Cells["D1"].Value = "Date";

                // Populate sample data rows
                dataSheet.Cells["A2"].Value = "Product1";
                dataSheet.Cells["B2"].Value = "Short description";
                dataSheet.Cells["C2"].Value = "Active";
                dataSheet.Cells["D2"].Value = DateTime.Now;

                dataSheet.Cells["A3"].Value = "Product2";
                // Very long description exceeding 255 characters
                dataSheet.Cells["B3"].Value = new string('X', 300);
                dataSheet.Cells["C3"].Value = "Inactive";
                dataSheet.Cells["D3"].Value = DateTime.Now.AddDays(-1);

                // Add a second data row to make the pivot more realistic
                dataSheet.Cells["A4"].Value = "Product3";
                dataSheet.Cells["B4"].Value = "Another description that is also quite long and definitely exceeds the 255‑character limit imposed by Excel 2003 compatibility mode.";
                dataSheet.Cells["C4"].Value = "Active";
                dataSheet.Cells["D4"].Value = DateTime.Now.AddDays(-2);

                // Add a new worksheet that will host the pivot table
                Worksheet pivotSheet = workbook.Worksheets.Add("PivotTable");

                // Define the source range for the pivot table (including headers)
                string sourceRange = "A1:D4";

                // Add the pivot table to the pivot sheet
                // Parameters: source range, destination cell, pivot table name, use same source (false)
                int pivotIndex = pivotSheet.PivotTables.Add(sourceRange, "A5", "DemoPivot", false);
                PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

                // Configure pivot fields
                // Row field: Product (column 0)
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);
                // Data field: Description (column 1) – we want to see the full text
                pivotTable.AddFieldToArea(PivotFieldType.Data, 1);
                // Optional: add Status as a column field
                pivotTable.AddFieldToArea(PivotFieldType.Column, 2);

                // IMPORTANT: Disable Excel 2003 compatibility to keep full text length
                pivotTable.IsExcel2003Compatible = false;

                // Refresh the pivot cache and calculate the pivot data
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Save the workbook to disk
                string outputPath = "PivotTableExcel2003CompatibilityDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("PivotTable.IsExcel2003Compatible was set to false, so long text values are preserved.");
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
