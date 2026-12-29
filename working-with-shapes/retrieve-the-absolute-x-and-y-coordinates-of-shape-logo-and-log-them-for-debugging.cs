using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsShapeCoordinates
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Adjust as necessary.
            const string inputFile = "input.xlsx";

            // Name of the shape whose coordinates we want to retrieve.
            const string targetShapeName = "Logo";

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // Assume the shape is on the first worksheet; you can iterate all worksheets if needed.
                Worksheet worksheet = workbook.Worksheets[0];

                // Find the shape by name.
                Shape logoShape = null;
                foreach (Shape shape in worksheet.Shapes)
                {
                    // Shape.Name may be null; guard against that.
                    if (!string.IsNullOrEmpty(shape.Name) && shape.Name.Equals(targetShapeName, StringComparison.OrdinalIgnoreCase))
                    {
                        logoShape = shape;
                        break;
                    }
                }

                if (logoShape == null)
                {
                    Console.WriteLine($"[DEBUG] Shape \"{targetShapeName}\" not found on worksheet \"{worksheet.Name}\".");
                    return;
                }

                // Retrieve absolute X (horizontal) and Y (vertical) coordinates.
                // LeftToCorner and TopToCorner are measured in pixels from the worksheet's left and top borders.
                int absoluteX = logoShape.LeftToCorner;
                int absoluteY = logoShape.TopToCorner;

                // Log the coordinates for debugging.
                Console.WriteLine("[DEBUG] Shape Coordinates:");
                Console.WriteLine($"        Name : {logoShape.Name}");
                Console.WriteLine($"        Type : {logoShape.AutoShapeType}");
                Console.WriteLine($"        X (pixels from left)  : {absoluteX}");
                Console.WriteLine($"        Y (pixels from top)   : {absoluteY}");

                // Optionally, you can also output the shape's width and height.
                Console.WriteLine($"        Width  : {logoShape.Width} pixels");
                Console.WriteLine($"        Height : {logoShape.Height} pixels");
            }
            catch (Exception ex)
            {
                // Log any unexpected errors.
                Console.WriteLine("[ERROR] An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}