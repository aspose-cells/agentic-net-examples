// Title: How to set a shape's Z‑order to 0 (send to back) and verify its position using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# move shape to back layer Z-order 0 | C# Aspose.Cells verify shape Z-order after ToFrontOrBack call | Set shape Z-order index 0 in an Excel workbook with Aspose.Cells | How to send overlapping shapes to the backmost layer using Aspose.Cells .NET | Check shape order in worksheet.Shapes collection Aspose.Cells
// Tags: Aspose.Cells shape Z-order manipulation | C# ToFrontOrBack method Aspose.Cells | worksheet.Shapes collection order verification | Aspose.Cells send shape to back layer | Excel workbook shape layering Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace ShapeZOrderDemo
{
    // The example creates a workbook, adds two overlapping rectangle shapes, uses the ToFrontOrBack method with a negative offset equal to the shape collection count to move the second shape to Z‑order 0 (back), verifies the new order by checking indices in the worksheet.Shapes collection, and saves the file as an .xlsx workbook.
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
                // shapeA will be added first, shapeB second (so B is on top by default)
                Shape shapeA = worksheet.Shapes.AddRectangle(2, 2, 150, 150, 0, 0);
                shapeA.Name = "ShapeA";
                shapeA.Fill.FillType = FillType.Solid;
                shapeA.Fill.SolidFill.Color = Color.LightGreen;

                Shape shapeB = worksheet.Shapes.AddRectangle(4, 4, 150, 150, 0, 0);
                shapeB.Name = "ShapeB";
                shapeB.Fill.FillType = FillType.Solid;
                shapeB.Fill.SolidFill.Color = Color.LightCoral;

                Console.WriteLine("Initial Z‑order:");
                Console.WriteLine($"  {shapeA.Name} is at index 0 (back)");
                Console.WriteLine($"  {shapeB.Name} is at index 1 (front)");

                // ------------------------------------------------------------
                // Send ShapeB to the backmost layer
                // Use ToFrontOrBack with a negative value larger than the collection count
                // ------------------------------------------------------------
                try
                {
                    shapeB.ToFrontOrBack(-worksheet.Shapes.Count);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error adjusting Z‑order: {ex.Message}");
                }

                // Verify the operation by checking the order of the shapes collection.
                // The Shapes collection preserves Z‑order: index 0 = back, last index = front.
                int indexA = worksheet.Shapes.IndexOf(shapeA);
                int indexB = worksheet.Shapes.IndexOf(shapeB);

                Console.WriteLine("\nAfter sending ShapeB to back:");
                Console.WriteLine($"  {shapeA.Name} index in Shapes collection: {indexA}");
                Console.WriteLine($"  {shapeB.Name} index in Shapes collection: {indexB}");

                if (indexB == 0 && indexA == 1)
                {
                    Console.WriteLine("Verification succeeded: ShapeB is now at Z‑order 0 (back).");
                }
                else
                {
                    Console.WriteLine("Verification failed: Unexpected Z‑order indices.");
                }

                // Save the workbook so the result can be inspected manually if needed
                string outputPath = "ShapeZOrderDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
