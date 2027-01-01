// Title: C# program to filter Excel shapes by AutoShapeType and apply fill color with Aspose.Cells
// Common Searches: how to filter shapes by AutoShapeType using Aspose.Cells in C# | change fill color of specific AutoShapeType shapes in an .xlsx with Aspose.Cells | add a comment rectangle shape next to processed shapes in Aspose.Cells C# | enumerate and modify shapes on all worksheets with Aspose.Cells .NET | parse AutoShapeType enum from command line argument in Aspose.Cells example
// Tags: AutoShapeType shape filtering Aspose.Cells | shape fill color modification Aspose.Cells C# | insert comment rectangle shape Aspose.Cells | worksheet shape enumeration Aspose.Cells .NET | command‑line AutoShapeType parsing C#

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeFilterDemo
{
    // The example validates command‑line arguments, loads an Excel workbook, parses a user‑provided AutoShapeType value, iterates through every worksheet and its shapes, and for each shape matching the specified AutoShapeType it changes the fill to light green, sets alternative text, and adds a nearby comment rectangle shape containing the shape type. The modified workbook is saved and the total number of processed shapes is reported, with comprehensive error handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length < 3)
            {
                Console.WriteLine("Usage: ShapeFilterDemo <input.xlsx> <output.xlsx> <AutoShapeType>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string shapeTypeName = args[2];

            // Verify input file existence
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Parse the AutoShapeType enum value (case‑insensitive)
            if (!Enum.TryParse<AutoShapeType>(shapeTypeName, true, out AutoShapeType targetShapeType))
            {
                Console.WriteLine($"Error: \"{shapeTypeName}\" is not a valid AutoShapeType.");
                Console.WriteLine("Valid values are:");
                foreach (var name in Enum.GetNames(typeof(AutoShapeType)))
                {
                    Console.WriteLine($"  {name}");
                }
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                int totalMatched = 0;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all shapes on the worksheet
                    foreach (Shape shape in sheet.Shapes)
                    {
                        // Filter by the exact AutoShapeType requested
                        if (shape.AutoShapeType == targetShapeType)
                        {
                            totalMatched++;

                            // Example processing: change fill color and add a comment
                            shape.Fill.SolidFill.Color = Color.LightGreen;
                            shape.AlternativeText = $"Processed {targetShapeType} shape";

                            // Add a simple comment shape near the processed shape
                            try
                            {
                                AddCommentShape(sheet, shape);
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine($"Failed to add comment for shape \"{shape.Name}\": {ex.Message}");
                            }

                            Console.WriteLine($"Processed shape \"{shape.Name}\" on sheet \"{sheet.Name}\".");
                        }
                    }
                }

                Console.WriteLine($"Total shapes matching {targetShapeType}: {totalMatched}");

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="sheet">Worksheet containing the original shape.</param>
        /// <param name="referenceShape">Shape that was processed.</param>
        private static void AddCommentShape(Worksheet sheet, Shape referenceShape)
        {
            // Determine position: place comment 10 pixels to the right of the original shape
            const int offsetX = 10;
            int commentLeft = referenceShape.Left + referenceShape.Width + offsetX;
            int commentTop = referenceShape.Top;

            // Add a rectangle auto shape as a comment background
            // Parameters: type, upperLeftRow, upperLeftColumn, top, left, height, width
            Shape commentShape = sheet.Shapes.AddAutoShape(
                AutoShapeType.Rectangle,
                0,               // upperLeftRow
                0,               // upperLeftColumn
                commentTop,      // top
                commentLeft,     // left
                50,              // height
                150);            // width

            // Style the comment shape
            commentShape.Fill.SolidFill.Color = Color.FromArgb(255, 255, 225); // Light yellow
            commentShape.Line.Weight = 1;
            commentShape.Line.DashStyle = MsoLineDashStyle.Solid;
            // Line color property may not be available in some versions; omit if not supported

            // Add text to the comment shape
            commentShape.Text = $"Processed {referenceShape.AutoShapeType}";
            commentShape.Font.Color = Color.Black;
            commentShape.Font.Size = 10;
            commentShape.Font.IsBold = false;
        }
    }
}
