// Title: How to send a shape to the back with a large negative Z‑order using Aspose.Cells for .NET and verify its position
// Common Searches: Aspose.Cells C# move shape to back using ToFrontOrBack with a negative value | check ZOrderPosition of shapes after sending one to the back in Aspose.Cells | set shape Z-order to a large negative number in Aspose.Cells .NET example | verify overlapping rectangle order after adjusting Z-order with Aspose.Cells
// Tags: Aspose.Cells ToFrontOrBack negative Z-order | C# shape Z-order manipulation Aspose.Cells | Aspose.Cells verify shape ZOrderPosition | Aspose.Cells overlapping shapes order handling | Aspose.Cells save workbook Xlsx after shape ordering

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeZOrderDemo
{
    // The example creates a workbook, adds two overlapping rectangle shapes, uses ToFrontOrBack(-1000) to move the first shape to the back, reads the ZOrderPosition of both shapes to confirm the backmost placement, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add two overlapping rectangle shapes
                // Shape A will be added first (initially at the back)
                Shape shapeA = worksheet.Shapes.AddRectangle(20, 20, 150, 150, 0, 0);
                shapeA.Name = "ShapeA";
                shapeA.Fill.FillType = FillType.Solid;
                shapeA.Fill.SolidFill.Color = System.Drawing.Color.LightCoral;

                // Shape B will be added second (initially in front of Shape A)
                Shape shapeB = worksheet.Shapes.AddRectangle(80, 80, 150, 150, 0, 0);
                shapeB.Name = "ShapeB";
                shapeB.Fill.FillType = FillType.Solid;
                shapeB.Fill.SolidFill.Color = System.Drawing.Color.LightSeaGreen;

                // Display initial Z-order positions
                Console.WriteLine("Initial Z-order positions:");
                Console.WriteLine($"  {shapeA.Name}: {shapeA.ZOrderPosition}");
                Console.WriteLine($"  {shapeB.Name}: {shapeB.ZOrderPosition}");

                // Send ShapeA to the back using a large negative number
                // According to the API, any value < 0 moves the shape to the back.
                shapeA.ToFrontOrBack(-1000);

                // Refresh the Z-order positions after the operation
                Console.WriteLine("\nAfter sending ShapeA to back (ToFrontOrBack(-1000)):");
                Console.WriteLine($"  {shapeA.Name}: {shapeA.ZOrderPosition}");
                Console.WriteLine($"  {shapeB.Name}: {shapeB.ZOrderPosition}");

                // Verify that ShapeA is now the backmost shape
                // The backmost shape should have the smallest ZOrderPosition (typically 0)
                if (shapeA.ZOrderPosition <= shapeB.ZOrderPosition)
                {
                    Console.WriteLine("\nVerification succeeded: ShapeA is at the back of the Z-order.");
                }
                else
                {
                    Console.WriteLine("\nVerification failed: ShapeA is not at the back as expected.");
                }

                // Save the workbook to inspect the result visually if needed
                string outputPath = "ShapeZOrderResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
