using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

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

            // Populate sample data for the pivot table
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Product");
            cells["C1"].PutValue("Quantity");

            cells["A2"].PutValue("Fruits");
            cells["B2"].PutValue("Apple");
            cells["C2"].PutValue(10);

            cells["A3"].PutValue("Fruits");
            cells["B3"].PutValue("Banana");
            cells["C3"].PutValue(15);

            cells["A4"].PutValue("Vegetables");
            cells["B4"].PutValue("Carrot");
            cells["C4"].PutValue(8);

            cells["A5"].PutValue("Vegetables");
            cells["B5"].PutValue("Tomato");
            cells["C5"].PutValue(12);

            // Create a pivot table based on the data range
            int pivotIndex = sheet.PivotTables.Add("A1:C5", "E1", "PivotTable1");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Configure the pivot table fields
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");
            pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");
            pivot.RefreshData();
            pivot.CalculateData();

            // Add a slicer linked to the "Category" field of the pivot table
            int slicerIndex = sheet.Slicers.Add(pivot, "Category", "CategorySlicer");
            Slicer slicer = sheet.Slicers[slicerIndex];

            // Position the slicer using precise pixel coordinates
            slicer.TopPixel = 100;    // distance from the top edge of the worksheet (in pixels)
            slicer.LeftPixel = 300;   // distance from the left edge of the worksheet (in pixels)

            // Optionally set size and other visual properties
            slicer.HeightPixel = 150;
            slicer.WidthPixel = 200;
            slicer.Caption = "Category Filter";

            // Save the workbook
            string outputPath = "SlicerPositionDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'. Slicer positioned at Top={slicer.TopPixel}, Left={slicer.LeftPixel}.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}