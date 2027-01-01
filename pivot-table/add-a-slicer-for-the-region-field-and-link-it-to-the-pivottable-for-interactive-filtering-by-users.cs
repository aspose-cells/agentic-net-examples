// Title: Create a Region slicer and attach it to a PivotTable in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to add a slicer for a column in an Aspose.Cells PivotTable using C# | Aspose.Cells C# example linking a slicer to a PivotTable | C# code to create an interactive Region slicer for Excel PivotTable with Aspose.Cells | add slicer to PivotTable and bind it to pivot cache using Aspose.Cells .NET | Aspose.Cells add slicer to worksheet and connect to pivot table programmatically
// Tags: Aspose.Cells add slicer C# | PivotTable slicer binding Aspose.Cells | Excel slicer creation .NET | Region field slicer PivotTable | Aspose.Cells workbook save XLSX

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace AsposeCellsSlicerDemo
{
    // The sample creates a workbook, populates it with Region, Product, and Sales data, builds a PivotTable, adds a slicer for the Region field at cell G3, connects the slicer to the PivotTable, refreshes the cache, calculates the data, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "PivotTableWithRegionSlicer.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 1. Populate sample data that includes a "Region" field
                // ------------------------------------------------------------
                cells["A1"].PutValue("Region");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Sales");

                string[] regions = { "North", "South", "East", "West", "North", "South", "East", "West" };
                string[] products = { "Apple", "Apple", "Apple", "Apple", "Banana", "Banana", "Banana", "Banana" };
                double[] sales = { 1200, 1500, 1100, 1300, 800, 950, 700, 850 };

                for (int i = 0; i < regions.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (1‑based)
                    cells[$"A{row}"].PutValue(regions[i]);
                    cells[$"B{row}"].PutValue(products[i]);
                    cells[$"C{row}"].PutValue(sales[i]);
                }

                // ------------------------------------------------------------
                // 2. Create a PivotTable based on the data range
                // ------------------------------------------------------------
                string sourceData = "=Sheet1!A1:C9";

                // Destination cell E3 (zero‑based row 2, column 4)
                int destRow = 2;
                int destColumn = 4;

                // Create options (no Name property in this version)
                PivotTableCreateOptions options = new PivotTableCreateOptions();

                // Add the pivot table; this overload returns the PivotTable object directly
                PivotTable pivot = sheet.PivotTables.Add(sourceData, destRow, destColumn, options);
                pivot.Name = "SalesPivot";

                // Add fields to the PivotTable
                pivot.AddFieldToArea(PivotFieldType.Row, "Region");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Refresh data using the recommended API and calculate
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 3. Add a slicer for the "Region" field and link it to the PivotTable
                // ------------------------------------------------------------
                // Place slicer starting at cell G3 (zero‑based row 2, column 6)
                int slicerRow = 2;
                int slicerColumn = 6;
                int slicerIndex = sheet.Slicers.Add(pivot, slicerRow, slicerColumn, "RegionSlicer");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Connect the slicer to the pivot table
                slicer.AddPivotConnection(pivot);

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
