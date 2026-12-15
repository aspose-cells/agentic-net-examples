// Title: Set PivotTable.IsExcel2003Compatible to true in Aspose.Cells C# to truncate strings over 255 characters before refreshing
// Common Searches: how to truncate long text in an Aspose.Cells pivot table to 255 characters using C# | Aspose.Cells C# set PivotTable.IsExcel2003Compatible before RefreshData | example of enabling Excel 2003 compatibility for a pivot table with Aspose.Cells | C# code to limit pivot table field values to 255 characters in Excel 2003 mode | Aspose.Cells pivot table 255‑character limit configuration in .NET
// Tags: Aspose.Cells pivot table Excel2003 mode | IsExcel2003Compatible property usage | pivot table string truncation 255 characters | refresh pivot table after setting compatibility | C# Aspose.Cells pivot table configuration

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableExcel2003CompatibilityDemo
{
    // The sample creates a workbook, adds a data sheet with short and long descriptions, builds a pivot table on a separate sheet, sets PivotTable.IsExcel2003Compatible to true so any text longer than 255 characters is truncated, refreshes and calculates the pivot, and saves the file as an .xlsx workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Populate header row
                dataSheet.Cells["A1"].Value = "Product";
                dataSheet.Cells["B1"].Value = "Description";

                // Add a short description row
                dataSheet.Cells["A2"].Value = "Product1";
                dataSheet.Cells["B2"].Value = "Short description";

                // Add a long description row (exceeds 255 characters)
                dataSheet.Cells["A3"].Value = "Product2";
                string longDescription = new string('X', 300); // 300 characters
                dataSheet.Cells["B3"].Value = longDescription;

                // Add a pivot table on a new worksheet
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");
                // The source range includes the header and both data rows
                int pivotIndex = pivotSheet.PivotTables.Add("=Data!A1:B3", "A5", "DemoPivot");
                PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

                // Configure pivot fields: Product as row, Description as data (count)
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);      // Product column
                pivotTable.AddFieldToArea(PivotFieldType.Data, 1);     // Description column

                // Explicitly set Excel 2003 compatibility to true
                // This will cause any string longer than 255 characters to be truncated when the pivot is refreshed
                pivotTable.IsExcel2003Compatible = true;

                // Refresh and calculate the pivot table data
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Save the workbook
                string outputPath = "PivotTableExcel2003CompatibleDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("PivotTable.IsExcel2003Compatible was set to true, so long strings are truncated to 255 characters.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
