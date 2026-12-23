// Title: Add five to a shape's Z-order position in an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to raise a shape's Z-order by a specific number using Aspose.Cells in C# | C# code to move an Excel shape forward five layers with Aspose.Cells | programmatically change the stacking order of shapes in an Aspose.Cells workbook | increase ZOrderPosition of a rectangle shape in a worksheet using Aspose.Cells .NET | adjust shape layer sequence in Excel file via Aspose.Cells API
// Tags: set ZOrderPosition property Aspose.Cells | shape stacking order manipulation .NET | advance shape layer position C# | shape Z-order adjustment Aspose.Cells | programmatic shape ordering workbook | Aspose.Cells shape layer control

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeZOrderAdjustment
{
    // The example creates a workbook, adds three colored rectangle shapes, prints their original Z-order positions, increments the ZOrderPosition of the second shape by five, optionally shows the equivalent ToFrontOrBack call, and saves the file as ZOrderAdjusted.xlsx so the updated layering can be inspected in Excel.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add three rectangle shapes to have a visible Z‑order stack
                // Parameters: upper left row, upper left column, top offset, left offset, height, width
                Shape shape1 = worksheet.Shapes.AddRectangle(5, 0, 10, 10, 120, 120);
                Shape shape2 = worksheet.Shapes.AddRectangle(10, 0, 30, 30, 120, 120);
                Shape shape3 = worksheet.Shapes.AddRectangle(15, 0, 50, 50, 120, 120);

                // Give each shape a distinct fill color so the order can be observed in the saved file
                shape1.Fill.FillType = FillType.Solid;
                shape1.Fill.SolidFill.Color = System.Drawing.Color.LightCoral;

                shape2.Fill.FillType = FillType.Solid;
                shape2.Fill.SolidFill.Color = System.Drawing.Color.LightGreen;

                shape3.Fill.FillType = FillType.Solid;
                shape3.Fill.SolidFill.Color = System.Drawing.Color.LightBlue;

                // Display the original Z‑order positions
                Console.WriteLine("Original Z‑order positions:");
                Console.WriteLine($"Shape1 (LightCoral) : {shape1.ZOrderPosition}");
                Console.WriteLine($"Shape2 (LightGreen) : {shape2.ZOrderPosition}");
                Console.WriteLine($"Shape3 (LightBlue) : {shape3.ZOrderPosition}");

                // Adjust the Z‑order of shape2 by adding five to its current value
                int originalZ = shape2.ZOrderPosition;
                int newZ = originalZ + 5;

                // The ZOrderPosition property can be set directly; Aspose.Cells will
                // automatically reposition the shape within the internal collection.
                shape2.ZOrderPosition = newZ;

                // Verify the change
                Console.WriteLine("\nAfter adding 5 to Shape2's Z‑order:");
                Console.WriteLine($"Shape2 new Z‑order position: {shape2.ZOrderPosition}");

                // Optionally demonstrate the same effect using ToFrontOrBack
                // This moves the shape forward by the same amount (5 positions)
                // shape2.ToFrontOrBack(5);

                // Save the workbook so the layer change can be inspected manually
                string outputPath = "ZOrderAdjusted.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'. Open it in Excel to see the layer order.");
            }
            catch (Exception ex)
            {
                // Do not hide failures – report them clearly
                Console.WriteLine("An error occurred while adjusting shape Z‑order:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
