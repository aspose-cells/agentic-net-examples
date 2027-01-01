using System;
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

            // Insert an auto shape (Rectangle) into the worksheet
            // Parameters: AutoShapeType, upper left row, upper left column, top offset, left offset, width, height
            Shape shape = sheet.Shapes.AddAutoShape(
                AutoShapeType.Rectangle, // shape type
                2,   // upper left row (zero‑based)
                0,   // upper left column (zero‑based)
                2,   // top offset (pixels)
                0,   // left offset (pixels)
                150, // width (pixels)
                100  // height (pixels)
            );

            // Assign a unique name to the shape for later reference
            string uniqueName = "MyUniqueRectangle";
            shape.Name = uniqueName;

            // Set some visual properties (optional)
            shape.Fill.FillType = FillType.Solid;
            shape.Fill.SolidFill.Color = System.Drawing.Color.LightGreen;
            shape.Line.Weight = 2;
            shape.Line.DashStyle = MsoLineDashStyle.Solid;

            // Retrieve the shape later using its name and modify it
            Shape retrievedShape = sheet.Shapes[uniqueName];
            retrievedShape.RotationAngle = 45; // rotate 45 degrees as a demonstration

            // Save the workbook
            string outputPath = "ShapeWithNameDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'. Shape '{uniqueName}' was added and modified.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}