// Title: Adjust Z‑order of overlapping rectangle shapes step‑by‑step with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set shape Z order to back and then bring forward | how to use ToFrontOrBack method to reorder shapes in an Excel worksheet with Aspose.Cells | incrementally change Z‑order of a rectangle shape in Aspose.Cells .NET example | retrieve shape index after moving shape forward Aspose.Cells C# | visualize shape layering after Z‑order changes using Aspose.Cells
// Tags: Aspose.Cells shape Z-order manipulation C# | Aspose.Cells add overlapping rectangles worksheet | Aspose.Cells ToFrontOrBack method usage | Aspose.Cells shape index retrieval | Aspose.Cells save workbook with layered shapes

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsZOrderDemo
{
    // The example creates three overlapping rectangle shapes on a worksheet, sends one shape to the back with ToFrontOrBack(-1000), then moves it forward step by step while printing its Z‑order index, and finally saves the workbook so the layering effect can be inspected.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 1. Add three overlapping rectangle shapes with distinct fill colors
                // -----------------------------------------------------------------
                // Shape 1 (bottom-most initially)
                Shape shape1 = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 150);
                shape1.Fill.FillType = FillType.Solid;
                shape1.Fill.SolidFill.Color = System.Drawing.Color.LightCoral;
                shape1.Line.Weight = 2;
                shape1.Line.DashStyle = MsoLineDashStyle.Solid;

                // Shape 2 (middle)
                Shape shape2 = worksheet.Shapes.AddRectangle(3, 30, 3, 30, 150, 150);
                shape2.Fill.FillType = FillType.Solid;
                shape2.Fill.SolidFill.Color = System.Drawing.Color.LightGreen;
                shape2.Line.Weight = 2;
                shape2.Line.DashStyle = MsoLineDashStyle.Solid;

                // Shape 3 (top-most initially)
                Shape shape3 = worksheet.Shapes.AddRectangle(4, 60, 4, 60, 150, 150);
                shape3.Fill.FillType = FillType.Solid;
                shape3.Fill.SolidFill.Color = System.Drawing.Color.LightBlue;
                shape3.Line.Weight = 2;
                shape3.Line.DashStyle = MsoLineDashStyle.Solid;

                // -----------------------------------------------------------------
                // 2. Reset Z‑order of shape1 to the very back (lowest Z‑order)
                // -----------------------------------------------------------------
                // Sending a shape far back with a large negative value guarantees it becomes the backmost.
                shape1.ToFrontOrBack(-1000);
                Console.WriteLine("After sending shape1 to back:");
                PrintShapeZOrder(worksheet, shape1);

                // -----------------------------------------------------------------
                // 3. Incrementally bring shape1 forward and observe the change
                // -----------------------------------------------------------------
                // We'll move shape1 forward one step at a time and print its current Z‑order index.
                for (int step = 1; step <= 3; step++)
                {
                    shape1.ToFrontOrBack(1); // Move one position forward
                    Console.WriteLine($"After moving shape1 forward {step} step(s):");
                    PrintShapeZOrder(worksheet, shape1);
                }

                // -----------------------------------------------------------------
                // 4. Save the workbook so the visual layering can be inspected
                // -----------------------------------------------------------------
                string outputPath = "ZOrderDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\". Open it to see the final layering.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void PrintShapeZOrder(Worksheet worksheet, Shape shape)
        {
            // ShapeCollection inherits CollectionBase<Shape>, which provides IndexOf.
            int index = worksheet.Shapes.IndexOf(shape);
            Console.WriteLine($"  Shape ID: {shape.CreateId}, Z‑order index in collection: {index}");
        }
    }
}
