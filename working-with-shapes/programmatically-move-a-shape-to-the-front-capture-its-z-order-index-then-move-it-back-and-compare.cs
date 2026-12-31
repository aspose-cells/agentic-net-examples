using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Add two overlapping rectangle shapes
            // shapeA will be placed first, shapeB on top of it
            Shape shapeA = sheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 150);
            shapeA.Name = "ShapeA";
            shapeA.Fill.FillType = FillType.Solid;
            shapeA.Fill.SolidFill.Color = Color.LightGreen;

            Shape shapeB = sheet.Shapes.AddRectangle(4, 0, 4, 0, 150, 150);
            shapeB.Name = "ShapeB";
            shapeB.Fill.FillType = FillType.Solid;
            shapeB.Fill.SolidFill.Color = Color.LightCoral;

            // Initial state (no direct Z‑order property in Aspose.Cells)
            Console.WriteLine("Initial state: ShapeA added before ShapeB (ShapeB is on top).");

            // Bring ShapeA to the front (positive orders moves forward)
            shapeA.ToFrontOrBack(1);
            Console.WriteLine("After moving ShapeA to front: ShapeA should now be on top of ShapeB.");

            // Send ShapeA back (negative orders moves backward)
            shapeA.ToFrontOrBack(-1);
            Console.WriteLine("After moving ShapeA back: ShapeA should be behind ShapeB again.");

            // Save the workbook to verify the visual result
            string outputPath = "ShapeZOrderDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"\nWorkbook saved as '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}