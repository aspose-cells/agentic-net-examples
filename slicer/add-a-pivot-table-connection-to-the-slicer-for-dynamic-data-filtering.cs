// Title: Create and link a slicer to a pivot table for dynamic filtering using Aspose.Cells for .NET (C#)
// Common Searches: how to add a slicer to a pivot table with Aspose.Cells C# | Aspose.Cells C# connect slicer to pivot table for dynamic filtering | programmatically link slicer and pivot table in .xlsx using Aspose.Cells | C# example of slicer‑pivot connection with Aspose.Cells | Aspose.Cells .NET create slicer that controls a pivot table
// Tags: slicer‑pivot linkage Aspose.Cells | programmatic slicer creation C# | pivot table dynamic filter via slicer .NET | Aspose.Cells workbook slicer integration | refresh pivot data Aspose.Cells C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace PivotSlicerConnectionDemo
{
    // The example demonstrates how to generate a workbook, populate it with sample data, create a pivot table, add a slicer, connect the slicer to the pivot table for dynamic filtering, refresh and calculate the pivot data, and finally save the file as an .xlsx document using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // -------------------------------------------------
                // 1. Populate sample data for the pivot table
                // -------------------------------------------------
                Cells cells = sheet.Cells;
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Quantity");
                cells["A2"].PutValue("Fruit");
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(120);
                cells["A3"].PutValue("Fruit");
                cells["B3"].PutValue("Orange");
                cells["C3"].PutValue(80);
                cells["A4"].PutValue("Vegetable");
                cells["B4"].PutValue("Carrot");
                cells["C4"].PutValue(150);
                cells["A5"].PutValue("Vegetable");
                cells["B5"].PutValue("Broccoli");
                cells["C5"].PutValue(90);

                // -------------------------------------------------
                // 2. Create a pivot table based on the data range
                // -------------------------------------------------
                // Define the source data range (including headers)
                string sourceRange = "A1:C5";

                // Destination top‑left cell for the pivot table
                string pivotDestination = "E3";

                // Add the pivot table to the worksheet
                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIndex = pivotTables.Add(sourceRange, pivotDestination, "SalesPivot");
                PivotTable pivotTable = pivotTables[pivotIndex];

                // Configure the pivot fields
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Product");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Quantity");

                // Refresh and calculate the pivot data
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // -------------------------------------------------
                // 3. Add a slicer linked to the pivot table
                // -------------------------------------------------
                // The slicer will be placed at cell G1 (row 0, column 6)
                // Overload: Add(PivotTable pivotTable, int firstRow, int firstColumn, string name)
                int slicerIndex = sheet.Slicers.Add(pivotTable, 0, 6, "CategorySlicer");
                Slicer slicer = sheet.Slicers[slicerIndex];

                // -------------------------------------------------
                // 4. Connect the slicer to the pivot table (dynamic filtering)
                // -------------------------------------------------
                // This step ensures the slicer controls the pivot table.
                slicer.AddPivotConnection(pivotTable);

                // -------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------
                string outputPath = "PivotSlicerConnectionDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
