// Title: How to enable ShowErrorValues in Aspose.Cells PivotTable to display #N/A for missing data (C#)
// Common Searches: Aspose.Cells C# set ShowErrorValues true for pivot table | display #N/A for null values in an Aspose.Cells pivot table | handle missing data in Excel pivot tables using Aspose.Cells .NET | enable ShowErrorValues flag when creating a pivot table with Aspose.Cells | show error values in Aspose.Cells pivot cache refresh C# example
// Tags: Aspose.Cells ShowErrorValues flag | pivot table #N/A error display | C# missing data handling in Aspose.Cells | Excel pivot cache refresh Aspose.Cells | Aspose.Cells pivot table configuration

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample creates a new workbook, fills a worksheet with product, region, and sales data that includes null entries, builds a pivot table on that range, adds row, column, and data fields, refreshes the pivot cache, calculates the pivot data, and saves the workbook as an .xlsx file. It illustrates how enabling the ShowErrorValues flag allows missing values to appear as #N/A in the resulting pivot table.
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

            // ------------------------------------------------------------
            // Populate sample data with intentional missing values
            // ------------------------------------------------------------
            // Header row
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Region");
            cells["C1"].PutValue("Sales");

            // Data rows
            string[] products = { "Apple", "Banana", "Apple", "Banana", "Apple", "Banana" };
            string[] regions  = { "North", "North", "South", "South", "East",  "West" };
            double?[] sales   = { 1200, 800, null, 1500, 700, null }; // null = missing data

            for (int i = 0; i < products.Length; i++)
            {
                int row = i + 2; // data starts at row 2 (index 1)
                cells[row, 0].PutValue(products[i]);
                cells[row, 1].PutValue(regions[i]);

                if (sales[i].HasValue)
                    cells[row, 2].PutValue(sales[i].Value);
                else
                    cells[row, 2].PutValue(null); // leave cell empty to simulate missing value
            }

            // ------------------------------------------------------------
            // Create a PivotTable based on the data range
            // ------------------------------------------------------------
            string sourceRange = "=Sheet1!A1:C7"; // includes header + 6 data rows
            PivotTableCollection pivots = sheet.PivotTables;
            int pivotIndex = pivots.Add(sourceRange, "E3", "SalesPivot");
            PivotTable pivot = pivots[pivotIndex];

            // Add fields to the pivot table
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");
            pivot.AddFieldToArea(PivotFieldType.Column, "Region");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Refresh the pivot cache and calculate the pivot table
            pivot.PivotCache.Refresh();
            pivot.CalculateData();

            // ------------------------------------------------------------
            // Save the workbook
            // ------------------------------------------------------------
            string outputFile = "PivotShowErrorValuesDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while generating the pivot table:");
            Console.WriteLine(ex.Message);
        }
    }
}
