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

            // Add a pivot table based on the data range
            int pivotIndex = sheet.PivotTables.Add("A1:C5", "E1", "PivotTable1");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Configure the pivot table fields
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Product");
            pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");
            pivot.RefreshData();
            pivot.CalculateData();

            // Add a slicer linked to the "Category" field of the pivot table
            int slicerIndex = sheet.Slicers.Add(pivot, "Category", "CategorySlicer");
            Slicer slicer = sheet.Slicers[slicerIndex];

            // Optional: set a caption for the slicer
            slicer.Caption = "Category";

            // Resize the slicer by assigning explicit height and width (in pixels)
            slicer.HeightPixel = 150; // Height in pixels
            slicer.WidthPixel = 250;  // Width in pixels

            // Ensure layout consistency by setting the number of columns (optional)
            slicer.NumberOfColumns = 1;

            // Save the workbook to a file
            string outputPath = "SlicerResized.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}