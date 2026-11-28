// Title: How to read a shape’s absolute position and align another shape to the same coordinates with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells get shape pixel coordinates | Aspose.Cells set shape LeftToCorner and TopToCorner values | Copy location of one Excel shape to another using Aspose.Cells | Retrieve absolute position of a rectangle shape in a worksheet | Align an ellipse to a rectangle’s position with Aspose.Cells .NET
// Tags: Aspose.Cells shape LeftToCorner property | Aspose.Cells shape TopToCorner property | align two shapes Aspose.Cells | copy shape coordinates Excel .NET | retrieve shape absolute position Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeAlignmentDemo
{
    // The example creates a workbook, adds a rectangle (source) and an ellipse (target) to the first worksheet, reads the source shape's LeftToCorner and TopToCorner pixel offsets, assigns those offsets to the target shape to align it, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "AlignedShapes.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 2. Add two shapes to the worksheet
                //    - shapeA: the source shape whose position we will read
                //    - shapeB: the target shape that will be aligned to shapeA
                // ------------------------------------------------------------
                // Add a rectangle shape (shapeA)
                // Parameters: upper left row, upper left column, top offset, left offset, height, width
                Shape shapeA = worksheet.Shapes.AddRectangle(2, 2, 0, 0, 80, 150);
                shapeA.Name = "SourceRectangle";
                shapeA.AlternativeText = "Source shape";

                // Add an ellipse shape (shapeB) at an arbitrary different location
                // Use AddAutoShape with AutoShapeType.Oval to create an ellipse
                Shape shapeB = worksheet.Shapes.AddAutoShape(AutoShapeType.Oval, 5, 5, 0, 0, 80, 150);
                shapeB.Name = "TargetEllipse";
                shapeB.AlternativeText = "Target shape (will be aligned)";

                // ------------------------------------------------------------
                // 3. Retrieve the absolute position of shapeA
                //    LeftToCorner  -> horizontal offset from the worksheet's left border (pixels)
                //    TopToCorner   -> vertical offset from the worksheet's top border (pixels)
                // ------------------------------------------------------------
                int sourceLeft = shapeA.LeftToCorner;
                int sourceTop = shapeA.TopToCorner;

                Console.WriteLine($"Source shape position: LeftToCorner = {sourceLeft}, TopToCorner = {sourceTop}");

                // ------------------------------------------------------------
                // 4. Align shapeB to the same coordinates as shapeA
                // ------------------------------------------------------------
                shapeB.LeftToCorner = sourceLeft;
                shapeB.TopToCorner = sourceTop;

                Console.WriteLine($"Target shape aligned to LeftToCorner = {shapeB.LeftToCorner}, TopToCorner = {shapeB.TopToCorner}");

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
