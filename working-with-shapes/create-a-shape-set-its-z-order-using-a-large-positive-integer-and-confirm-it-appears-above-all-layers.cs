// Title: Using ToFrontOrBack(int.MaxValue) to bring an oval shape above all other shapes in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# move shape to front with maximum Z-order value | Set shape Z-order to int.MaxValue in an Excel worksheet using Aspose.Cells | Verify that a shape is the topmost item after ToFrontOrBack in Aspose.Cells | C# example of reordering shapes with ToFrontOrBack in Aspose.Cells | How to bring an oval shape to the front in Aspose.Cells for .NET
// Tags: Aspose.Cells ToFrontOrBack Z-order | C# shape ordering in Excel worksheet | int.MaxValue shape Z-order Aspose.Cells | verify topmost shape index Aspose.Cells | add oval shape Aspose.Cells example

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ZOrderDemo
{
    // The sample creates a workbook, adds a rectangle and an oval shape, uses ToFrontOrBack(int.MaxValue) to move the oval to the front, checks that the oval occupies the last index in the worksheet's ShapeCollection, and saves the file as ZOrderDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add two shapes: a rectangle (shape1) and an oval (shape2)
                Shape shape1 = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 120, 80);
                shape1.Name = "RectangleShape";
                shape1.Fill.FillType = FillType.Solid;
                shape1.Fill.SolidFill.Color = System.Drawing.Color.LightCoral;

                Shape shape2 = worksheet.Shapes.AddOval(5, 0, 5, 0, 120, 80);
                shape2.Name = "OvalShape";
                shape2.Fill.FillType = FillType.Solid;
                shape2.Fill.SolidFill.Color = System.Drawing.Color.LightGreen;

                // Bring the oval shape to the front using a large positive integer
                // int.MaxValue is the largest possible positive integer
                shape2.ToFrontOrBack(int.MaxValue);
                Console.WriteLine($"Called ToFrontOrBack on '{shape2.Name}' with orders = {int.MaxValue}");

                // Verify that the oval shape is now the topmost shape in the collection
                ShapeCollection shapes = worksheet.Shapes;
                int shapeCount = shapes.Count;
                int ovalIndex = -1;

                for (int i = 0; i < shapeCount; i++)
                {
                    if (shapes[i].Name == shape2.Name)
                    {
                        ovalIndex = i;
                        break;
                    }
                }

                if (ovalIndex == -1)
                {
                    Console.WriteLine("Verification failed: Oval shape not found in the collection.");
                }
                else if (ovalIndex == shapeCount - 1)
                {
                    Console.WriteLine($"Verification succeeded: '{shape2.Name}' is at index {ovalIndex}, which is the topmost position.");
                }
                else
                {
                    Console.WriteLine($"Verification warning: '{shape2.Name}' is at index {ovalIndex}, but the topmost index is {shapeCount - 1}.");
                }

                // Save the workbook to a file
                string outputPath = "ZOrderDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
