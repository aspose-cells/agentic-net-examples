// Title: Get a shape’s absolute position in points and verify pixel‑to‑point conversion using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# retrieve shape absolute position in points | convert shape LeftToCorner pixel offset to points Aspose.Cells | compare Shape.Left value with pixel offsets in Aspose.Cells .NET | how to calculate shape position in Excel using Aspose.Cells | pixel to point conversion factor 72/96 Aspose.Cells shape
// Tags: shape absolute position points Aspose.Cells | pixel offset to point conversion Excel DPI | LeftToCorner property usage Aspose.Cells | Shape.Left measurement points | validate shape coordinates .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePositionDemo
{
    // The example creates a workbook, adds a rectangle shape, sets pixel offsets with LeftToCorner and TopToCorner, reads those offsets back, converts them to points using the 72/96 DPI factor, obtains the shape's absolute position via Shape.Left and Shape.Top (points), compares the converted values with the actual point measurements, outputs the comparison results, and saves the workbook.
    class Program
    {
        // Conversion factor from pixels to points (Excel assumes 96 DPI).
        private const double PixelsToPointsFactor = 72.0 / 96.0;

        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add a rectangle shape.
                // Parameters: upperLeftRow, top (pixel offset), upperLeftColumn, left (pixel offset), height (pixels), width (pixels)
                RectangleShape rectangle = worksheet.Shapes.AddRectangle(2, 0, 1, 0, 100, 200);
                Shape shape = rectangle; // work with the base Shape type

                // 3. Set explicit pixel offsets from the worksheet's left and top borders.
                int pixelLeft = 120; // pixels from the left border
                int pixelTop = 80;   // pixels from the top border
                shape.LeftToCorner = pixelLeft;
                shape.TopToCorner = pixelTop;

                // 4. Retrieve the pixel offsets back from the shape.
                int retrievedPixelLeft = shape.LeftToCorner;
                int retrievedPixelTop = shape.TopToCorner;

                // 5. Convert the pixel offsets to points.
                double expectedLeftPoints = retrievedPixelLeft * PixelsToPointsFactor;
                double expectedTopPoints = retrievedPixelTop * PixelsToPointsFactor;

                // 6. Retrieve the shape's absolute position in points (Shape.Left / Shape.Top are measured in points).
                double actualLeftPoints = shape.Left;
                double actualTopPoints = shape.Top;

                // 7. Output the values and compare.
                Console.WriteLine("=== Shape Position Comparison ===");
                Console.WriteLine($"Pixel offsets (LeftToCorner, TopToCorner): ({retrievedPixelLeft}, {retrievedPixelTop})");
                Console.WriteLine($"Converted to points (using 72/96 factor): ({expectedLeftPoints:F2}, {expectedTopPoints:F2})");
                Console.WriteLine($"Shape.Left (points): {actualLeftPoints:F2}");
                Console.WriteLine($"Shape.Top  (points): {actualTopPoints:F2}");

                const double tolerance = 0.01; // tolerance for floating‑point comparison
                bool leftMatches = Math.Abs(expectedLeftPoints - actualLeftPoints) <= tolerance;
                bool topMatches = Math.Abs(expectedTopPoints - actualTopPoints) <= tolerance;

                Console.WriteLine($"Left position matches: {leftMatches}");
                Console.WriteLine($"Top  position matches: {topMatches}");

                // 8. Save the workbook.
                string outputPath = "ShapePositionDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
