// Title: Change Z‑order of overlapping rectangle shapes in an Excel worksheet using Aspose.Cells for .NET (move to front then back)
// Common Searches: Aspose.Cells C# move a shape to the front layer and then send it to the back in the same worksheet | how to use ToFrontOrBack method to change shape Z‑order in an Excel file with Aspose.Cells | retrieve the index of a shape from worksheet.Shapes collection in Aspose.Cells for .NET | verify final shape order after moving a rectangle to front and back using Aspose.Cells | C# example for adjusting overlapping rectangle ordering in Excel with Aspose.Cells
// Tags: Aspose.Cells shape Z-order manipulation | C# ToFrontOrBack Excel API | overlapping rectangle ordering Aspose.Cells | front-to-back shape transition Aspose.Cells | shape index lookup worksheet.Shapes

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeOrderDemo
{
    // The sample creates a new workbook, adds two overlapping rectangle shapes, obtains their initial Z‑order indexes, moves the second shape to the front with ToFrontOrBack(10), immediately sends it back with ToFrontOrBack(-10), checks that its final index is 0 to confirm the backmost position, and saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "ShapeOrderDemo.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add two overlapping rectangle shapes
                //    AddRectangle requires row, column, row offset, column offset, height, width
                Shape shapeA = worksheet.Shapes.AddRectangle(5, 2, 0, 0, 150, 100);
                shapeA.Name = "ShapeA";
                shapeA.Fill.FillType = FillType.Solid;
                shapeA.Fill.SolidFill.Color = System.Drawing.Color.LightGreen;

                Shape shapeB = worksheet.Shapes.AddRectangle(6, 3, 0, 0, 150, 100);
                shapeB.Name = "ShapeB";
                shapeB.Fill.FillType = FillType.Solid;
                shapeB.Fill.SolidFill.Color = System.Drawing.Color.LightCoral;

                // 3. Helper to find a shape's index inside the Shapes collection
                int GetShapeIndex(Shape s)
                {
                    for (int i = 0; i < worksheet.Shapes.Count; i++)
                    {
                        if (worksheet.Shapes[i] == s)
                            return i;
                    }
                    return -1; // not found (should never happen)
                }

                // Initial indexes
                int indexAInitial = GetShapeIndex(shapeA);
                int indexBInitial = GetShapeIndex(shapeB);
                Console.WriteLine($"Initial Z‑order indexes -> ShapeA: {indexAInitial}, ShapeB: {indexBInitial}");

                // 4. Move shapeB to the front layer
                shapeB.ToFrontOrBack(10);
                int indexBAfterFront = GetShapeIndex(shapeB);
                Console.WriteLine($"After ToFrontOrBack(10) -> ShapeB index: {indexBAfterFront}");

                // 5. Immediately send shapeB to the back layer
                shapeB.ToFrontOrBack(-10);
                int indexBAfterBack = GetShapeIndex(shapeB);
                Console.WriteLine($"After ToFrontOrBack(-10) -> ShapeB index: {indexBAfterBack}");

                // 6. Verify final order (backmost shape should have index 0)
                if (indexBAfterBack == 0)
                {
                    Console.WriteLine("Verification succeeded: ShapeB is now the backmost shape.");
                }
                else
                {
                    Console.WriteLine("Verification failed: ShapeB is not the backmost shape.");
                }

                // 7. Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
