// Title: How to add a rectangle shape, send it behind gridlines with a negative Z‑order, and verify its position using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# move shape behind gridlines using negative ZOrder | Set shape ZOrderPosition to a negative value in Aspose.Cells .NET | Verify shape is behind other shapes after ToFrontOrBack call in C# | Create rectangle shape and place it at the back of worksheet layers with Aspose.Cells | How to check Z‑order of worksheet shapes in Aspose.Cells for .NET
// Tags: negative ZOrder shape Aspose.Cells | shape behind gridlines .NET | ToFrontOrBack method Aspose.Cells | worksheet shape ZOrderPosition verification | add rectangle shape to worksheet Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsShapeZOrderDemo
{
    // The example creates a new Workbook, adds a green rectangle shape, moves it to the back of the worksheet by calling ToFrontOrBack with a negative value (-5), adds a second red rectangle in front, reads each shape's ZOrderPosition to confirm the ordering, prints the verification result, and saves the workbook as ShapeZOrderDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Add the first shape (a rectangle). This shape will be sent
                //    behind the gridlines by using a negative Z‑order offset.
                // -----------------------------------------------------------------
                // Parameters: upper left row, top offset (pixels), upper left column,
                // left offset (pixels), height (pixels), width (pixels)
                Shape backShape = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 120, 120);
                backShape.Name = "BackShape";
                backShape.Fill.FillType = FillType.Solid;
                backShape.Fill.SolidFill.Color = System.Drawing.Color.LightGreen;
                backShape.Line.Weight = 1;
                backShape.Line.DashStyle = MsoLineDashStyle.Solid;

                // Send the shape to the back using a specific negative value.
                // The value -5 means “move 5 positions toward the back”.
                int negativeZOrder = -5;
                backShape.ToFrontOrBack(negativeZOrder);

                // -----------------------------------------------------------------
                // 3. Add a second shape (a rectangle) that will stay in front.
                // -----------------------------------------------------------------
                Shape frontShape = worksheet.Shapes.AddRectangle(5, 0, 5, 0, 120, 120);
                frontShape.Name = "FrontShape";
                frontShape.Fill.FillType = FillType.Solid;
                frontShape.Fill.SolidFill.Color = System.Drawing.Color.LightCoral;
                frontShape.Line.Weight = 1;
                frontShape.Line.DashStyle = MsoLineDashStyle.Solid;

                // -----------------------------------------------------------------
                // 4. Verify Z‑order positions.
                // -----------------------------------------------------------------
                // After calling ToFrontOrBack with a negative number, the shape
                // should have the lowest ZOrderPosition among all shapes.
                int backZ = backShape.ZOrderPosition;
                int frontZ = frontShape.ZOrderPosition;

                Console.WriteLine($"BackShape ZOrderPosition = {backZ}");
                Console.WriteLine($"FrontShape ZOrderPosition = {frontZ}");

                if (backZ < frontZ)
                {
                    Console.WriteLine("Verification succeeded: BackShape is behind FrontShape (and therefore beneath gridlines).");
                }
                else
                {
                    Console.WriteLine("Verification failed: Z‑order does not reflect the expected ordering.");
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook so the result can be inspected manually.
                // -----------------------------------------------------------------
                string outputPath = "ShapeZOrderDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be printed to the console.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
