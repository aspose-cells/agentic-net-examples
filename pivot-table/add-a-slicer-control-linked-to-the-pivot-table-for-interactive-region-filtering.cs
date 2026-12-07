// Title: Add a Region slicer to a PivotTable for interactive filtering using Aspose.Cells in C#
// Common Searches: how to add a region slicer to a pivot table with Aspose.Cells C# | Aspose.Cells example linking slicer to a pivot table field | C# code to create an interactive region filter in an Excel workbook | add slicer control to a pivot table using Aspose.Cells .NET | save Excel file with slicer attached to pivot table in C#
// Tags: Aspose.Cells add slicer to pivot table | C# region slicer linked to pivot table | Excel workbook slicer control example | Aspose.Cells pivot table interactive filter | Save workbook with slicer using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace AsposeCellsSlicerDemo
{
    // The sample creates a workbook, fills it with product, region, and sales data, builds a PivotTable, adds a slicer named "RegionSlicer" linked to the Region field for interactive filtering, and saves the file as PivotWithRegionSlicer.xlsx.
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

                // ------------------------------------------------------------
                // 1. Populate sample data with a "Region" column for slicer use
                // ------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[] products = { "Apple", "Apple", "Banana", "Banana", "Cherry", "Cherry", "Apple", "Banana", "Cherry" };
                string[] regions = { "North", "South", "North", "South", "North", "South", "East", "East", "East" };
                double[] sales = { 120, 150, 80, 95, 200, 210, 130, 85, 190 };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // data starts at row 2 (1‑based)
                    cells[$"A{row}"].PutValue(products[i]);
                    cells[$"B{row}"].PutValue(regions[i]);
                    cells[$"C{row}"].PutValue(sales[i]);
                }

                // ------------------------------------------------------------
                // 2. Create a PivotTable based on the data range
                // ------------------------------------------------------------
                // Define the source data range (including headers)
                string sourceData = "=Sheet1!A1:C10";

                // Add the PivotTable to the worksheet at cell E3
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add(sourceData, "E3", "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Configure the PivotTable fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");
                // Default aggregation is Sum; explicit setting omitted for compatibility

                // Apply a built‑in style (optional)
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the PivotTable data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 3. Add a Slicer linked to the PivotTable for the "Region" field
                // ------------------------------------------------------------
                // Add slicer at row 2, column 6 (zero‑based) with name "RegionSlicer"
                int slicerIndex = sheet.Slicers.Add(pivot, 2, 6, "RegionSlicer");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Link the slicer to the pivot table
                slicer.AddPivotConnection(pivot);

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "PivotWithRegionSlicer.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook with slicer:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
