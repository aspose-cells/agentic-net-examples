// Title: Get absolute pixel coordinates of a grouped shape and convert them to inches using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get absolute left and top of a shape inside a group | convert shape pixel offsets to inches in Excel using Aspose.Cells | recursive calculation of grouped shape position Aspose.Cells .NET | retrieve absolute position of nested shapes in an Excel worksheet with Aspose.Cells | how to determine grouped shape coordinates in pixels and inches in C#
// Tags: grouped shape absolute pixel position Aspose.Cells | pixel to inch conversion for Excel shapes .NET | recursive group offset calculation Aspose.Cells | excel shape coordinate extraction C# | nested shape position determination Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePositionReporter
{
    // The example loads an Excel workbook with Aspose.Cells, iterates through all worksheet shapes (including GroupShape objects), recursively adds parent group offsets to obtain each shape's absolute left and top positions in pixels, converts those pixel values to inches assuming 96 DPI, and outputs the shape name, type, pixel coordinates, inch measurements, and group status.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook that contains a grouped shape.
            // Adjust the path as needed; the file must exist.
            string inputPath = "GroupedShapeDemo.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Iterate through all shapes on the worksheet.
                foreach (Shape shape in worksheet.Shapes)
                {
                    // Only process shapes that are part of a group (GroupShape) or the group itself.
                    // GroupShape also derives from Shape, so we treat it the same way.
                    var (absLeft, absTop) = GetAbsolutePixelPosition(shape);

                    // Convert pixels to inches (standard screen DPI = 96).
                    double leftInches = absLeft / 96.0;
                    double topInches  = absTop  / 96.0;

                    // Report the results.
                    Console.WriteLine("--------------------------------------------------");
                    Console.WriteLine($"Shape Name          : {shape.Name}");
                    Console.WriteLine($"Shape Type          : {shape.GetType().Name}");
                    Console.WriteLine($"Absolute Left (px)  : {absLeft}");
                    Console.WriteLine($"Absolute Top (px)   : {absTop}");
                    Console.WriteLine($"Absolute Left (in)  : {leftInches:F3}");
                    Console.WriteLine($"Absolute Top (in)   : {topInches:F3}");
                    Console.WriteLine($"Is Group Shape?    : {shape is GroupShape}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Recursively calculates the absolute pixel position of a shape.
        /// For a shape inside a group, its LeftToCorner/TopToCorner are relative to the group.
        /// This method adds the group's absolute offset until the top‑most container is reached.
        /// </summary>
        /// <param name="shape">The shape whose absolute position is required.</param>
        /// <returns>Tuple containing absolute left and top offsets in pixels.</returns>
        private static (int left, int top) GetAbsolutePixelPosition(Shape shape)
        {
            // Base offsets are the shape's own offsets from its immediate container.
            int left = shape.LeftToCorner;
            int top  = shape.TopToCorner;

            // If the shape belongs to a group, add the group's absolute offsets.
            if (shape.Group != null)
            {
                var (groupLeft, groupTop) = GetAbsolutePixelPosition(shape.Group);
                left += groupLeft;
                top  += groupTop;
            }

            return (left, top);
        }
    }
}
