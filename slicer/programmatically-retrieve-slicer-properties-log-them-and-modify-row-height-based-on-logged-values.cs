using System;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Pivot;

class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a new workbook and populate sample data
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Sample data for a pivot table
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Value");
            cells["A2"].PutValue("A");
            cells["B2"].PutValue(10);
            cells["A3"].PutValue("B");
            cells["B3"].PutValue(20);
            cells["A4"].PutValue("A");
            cells["B4"].PutValue(30);
            cells["A5"].PutValue("C");
            cells["B5"].PutValue(40);

            // ------------------------------------------------------------
            // 2. Add a pivot table based on the sample data
            // ------------------------------------------------------------
            int pivotIndex = worksheet.PivotTables.Add("A1:B5", "D1", "PivotTable1");
            PivotTable pivotTable = worksheet.PivotTables[pivotIndex];
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Value");
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // ------------------------------------------------------------
            // 3. Add a slicer linked to the pivot table's "Category" field
            // ------------------------------------------------------------
            int slicerIndex = worksheet.Slicers.Add(pivotTable, "Category", "CategorySlicer");
            Slicer slicer = worksheet.Slicers[slicerIndex];

            // Set some slicer properties for demonstration purposes
            slicer.Caption = "Category Slicer";
            slicer.NumberOfColumns = 2;
            slicer.StyleType = SlicerStyleType.SlicerStyleLight2;
            slicer.HeightPixel = 120;   // Height in pixels
            slicer.WidthPixel = 200;    // Width in pixels
            slicer.TopPixel = 50;
            slicer.LeftPixel = 50;

            // ------------------------------------------------------------
            // 4. Retrieve and log slicer properties
            // ------------------------------------------------------------
            Console.WriteLine("=== Slicer Properties ===");
            Console.WriteLine($"Caption           : {slicer.Caption}");
            Console.WriteLine($"Number of Columns : {slicer.NumberOfColumns}");
            Console.WriteLine($"Style Type        : {slicer.StyleType}");
            Console.WriteLine($"Height (pixels)   : {slicer.HeightPixel}");
            Console.WriteLine($"Width (pixels)    : {slicer.WidthPixel}");
            Console.WriteLine($"Top (pixels)      : {slicer.TopPixel}");
            Console.WriteLine($"Left (pixels)     : {slicer.LeftPixel}");

            // ------------------------------------------------------------
            // 5. Modify a row height based on a logged slicer value
            //    Example rule: if slicer height > 100 pixels, set row 1 height to 30 points,
            //    otherwise set it to 15 points.
            // ------------------------------------------------------------
            double newRowHeight = slicer.HeightPixel > 100 ? 30.0 : 15.0;
            // Row index is zero‑based; row 1 corresponds to index 0
            worksheet.Cells.SetRowHeight(0, newRowHeight);
            Console.WriteLine($"Row 1 height set to {newRowHeight} points based on slicer height.");

            // ------------------------------------------------------------
            // 6. Save the workbook
            // ------------------------------------------------------------
            string outputPath = "SlicerDemo_Output.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Log any unexpected errors
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}