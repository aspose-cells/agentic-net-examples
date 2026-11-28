// Title: How to filter Rectangle and Oval AutoShape objects and modify their appearance in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# filter worksheet shapes by AutoShapeType | Change fill color of rectangle and oval auto shapes in Excel using Aspose.Cells | Rotate specific auto shapes 15 degrees with Aspose.Cells .NET | Add alternative text to selected shapes in an Excel workbook using C# | Iterate over all shapes in a worksheet and process only certain types Aspose.Cells
// Tags: filter auto shapes by type Aspose.Cells | set auto shape fill color Excel .NET | apply rotation angle to Excel shapes C# | add alternative text to auto shapes Aspose.Cells | iterate worksheet shapes collection Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeFilterDemo
{
    // The example creates an Excel file, adds Rectangle, Oval, and Diamond auto shapes, saves it, then reloads the workbook, iterates through each worksheet's shape collection, selects only Rectangle and Oval shapes, changes their fill color to LimeGreen, rotates them 15 degrees, assigns alternative text, and saves the modified workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the demo files
            string createdFile = "shapes_demo.xlsx";
            string filteredFile = "filtered_shapes.xlsx";

            try
            {
                // ------------------------------------------------------------
                // Step 1: Create a workbook and add various auto shapes
                // ------------------------------------------------------------
                Workbook wbCreate = new Workbook();
                Worksheet wsCreate = wbCreate.Worksheets[0];

                // Add a Rectangle shape
                Shape rectShape = wsCreate.Shapes.AddAutoShape(
                    AutoShapeType.Rectangle, // type
                    2,   // upper left row
                    1,   // upper left column
                    0,   // upper left row offset in pixels
                    0,   // upper left column offset in pixels
                    120, // width in pixels
                    80   // height in pixels
                );
                rectShape.Name = "MyRectangle";
                rectShape.Fill.SolidFill.Color = Color.LightBlue;

                // Add an Oval shape
                Shape ovalShape = wsCreate.Shapes.AddAutoShape(
                    AutoShapeType.Oval,
                    5,
                    1,
                    0,
                    0,
                    100,
                    100
                );
                ovalShape.Name = "MyOval";
                ovalShape.Fill.SolidFill.Color = Color.LightCoral;

                // Add a Diamond shape (will be ignored by filter)
                Shape diamondShape = wsCreate.Shapes.AddAutoShape(
                    AutoShapeType.Diamond,
                    8,
                    1,
                    0,
                    0,
                    100,
                    100
                );
                diamondShape.Name = "MyDiamond";
                diamondShape.Fill.SolidFill.Color = Color.LightGreen;

                // Save the workbook with the shapes
                wbCreate.Save(createdFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook with shapes saved to '{createdFile}'.");

                // ------------------------------------------------------------
                // Step 2: Load the workbook and filter shapes by AutoShapeType
                // ------------------------------------------------------------
                Workbook wbLoad = new Workbook(createdFile);
                foreach (Worksheet ws in wbLoad.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet: {ws.Name}");

                    // Iterate through all shapes in the worksheet
                    for (int i = 0; i < ws.Shapes.Count; i++)
                    {
                        Shape shape = ws.Shapes[i];

                        // Ensure the shape is an auto shape (has AutoShapeType property)
                        // All Shape objects expose AutoShapeType, but we still check for NotPrimitive
                        AutoShapeType shapeType = shape.AutoShapeType;

                        // Define the criteria: we want only Rectangle or Oval shapes
                        bool matchesCriteria = shapeType == AutoShapeType.Rectangle ||
                                               shapeType == AutoShapeType.Oval;

                        if (matchesCriteria)
                        {
                            Console.WriteLine($"- Shape '{shape.Name}' (Index {i}) is a {shapeType} and will be processed.");

                            // Example processing: change fill color to LimeGreen and set a rotation
                            shape.Fill.SolidFill.Color = Color.LimeGreen;
                            shape.RotationAngle = 15; // rotate 15 degrees

                            // Optionally, add a text label
                            shape.AlternativeText = $"Processed {shapeType}";
                        }
                        else
                        {
                            Console.WriteLine($"- Shape '{shape.Name}' (Index {i}) is a {shapeType} and does NOT match criteria.");
                        }
                    }
                }

                // Save the modified workbook
                wbLoad.Save(filteredFile, SaveFormat.Xlsx);
                Console.WriteLine($"Filtered workbook saved to '{filteredFile}'.");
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
