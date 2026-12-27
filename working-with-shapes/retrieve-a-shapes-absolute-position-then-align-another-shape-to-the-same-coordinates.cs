// Title: Retrieve a shape’s absolute position and align another shape to the same coordinates using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get shape absolute coordinates LeftToCorner TopToCorner | How to align an ellipse shape to a rectangle shape in an Excel worksheet using Aspose.Cells | Aspose.Cells example for positioning shapes based on another shape’s location | Retrieve and reuse shape position values in Aspose.Cells for .NET | Set shape LeftToCorner and TopToCorner to match another shape in C#
// Tags: retrieve shape absolute position Aspose.Cells C# | align shapes using LeftToCorner TopToCorner Aspose.Cells | add rectangle and oval shapes worksheet Aspose.Cells | position ellipse to match rectangle coordinates Aspose.Cells | shape alignment example Aspose.Cells .NET | Aspose.Cells shape positioning API

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeAlignmentDemo
{
    // The sample creates a workbook, adds a rectangle shape, reads its LeftToCorner and TopToCorner values, then adds an oval shape and sets its LeftToCorner and TopToCorner to the rectangle's coordinates, finally saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add a rectangle shape to the worksheet.
                // Parameters: upperLeftRow, upperLeftColumn, upperLeftRowOffset, upperLeftColumnOffset, height, width
                Shape rectShape = worksheet.Shapes.AddRectangle(2, 2, 0, 0, 100, 150);
                rectShape.Fill.FillType = FillType.Solid;
                rectShape.Fill.SolidFill.Color = Color.LightBlue;
                rectShape.Line.Weight = 2; // line thickness

                // 3. Retrieve the absolute position of the rectangle.
                int rectLeft = rectShape.LeftToCorner;
                int rectTop = rectShape.TopToCorner;
                Console.WriteLine($"Rectangle position - LeftToCorner: {rectLeft}, TopToCorner: {rectTop}");

                // 4. Add an ellipse (oval) shape using AddAutoShape with AutoShapeType.Oval.
                Shape ellipseShape = worksheet.Shapes.AddAutoShape(AutoShapeType.Oval, 5, 5, 0, 0, 100, 150);
                ellipseShape.Fill.FillType = FillType.Solid;
                ellipseShape.Fill.SolidFill.Color = Color.LightCoral;
                ellipseShape.Line.Weight = 2; // line thickness

                // 5. Align the ellipse to the rectangle's absolute position.
                ellipseShape.LeftToCorner = rectLeft;
                ellipseShape.TopToCorner = rectTop;
                Console.WriteLine($"Ellipse aligned to - LeftToCorner: {ellipseShape.LeftToCorner}, TopToCorner: {ellipseShape.TopToCorner}");

                // 6. Save the workbook.
                string outputPath = "AlignedShapes.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while aligning shapes:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
