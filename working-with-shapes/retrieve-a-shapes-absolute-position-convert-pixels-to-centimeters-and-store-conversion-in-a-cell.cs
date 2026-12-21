// Title: Retrieve a shape's absolute pixel position, convert it to centimeters, and write the results to Excel cells using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get shape left and top offsets in pixels | convert shape pixel coordinates to centimeters with Aspose.Cells | write shape position measurements to worksheet cells using Aspose.Cells | C# Aspose.Cells pixel to cm conversion for shape placement | store shape offsets and converted values in Excel file with Aspose.Cells
// Tags: shape absolute position Aspose.Cells | pixel to centimeter conversion Aspose.Cells | write shape measurements to Excel worksheet | retrieve shape offsets C# | convert shape coordinates from pixels to cm

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePositionToCentimeters
{
    // The example creates a workbook, adds a rectangle shape, reads its LeftToCorner and TopToCorner pixel offsets, converts those offsets to centimeters using the 2.54 / 96 factor, writes both pixel and centimeter values into specific cells, and saves the file as ShapePositionConversion.xlsx.
    class Program
    {
        // Conversion factor: 1 pixel = 2.54 cm / 96 DPI
        private const double PixelsToCentimeters = 2.54 / 96.0;

        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a rectangle shape to the worksheet.
                // Parameters: upper left row, upper left column, upper left offset (pixels),
                // width (pixels), height (pixels), placement type (0 = FreeFloating)
                Shape shape = worksheet.Shapes.AddRectangle(2, 1, 0, 150, 100, 0);

                // Optionally set explicit position values (pixels) for demonstration
                shape.LeftToCorner = 120; // horizontal offset from left border
                shape.TopToCorner = 80;   // vertical offset from top border

                // Retrieve the absolute position in pixels
                int leftPixels = shape.LeftToCorner;
                int topPixels = shape.TopToCorner;

                // Convert pixels to centimeters
                double leftCm = Math.Round(leftPixels * PixelsToCentimeters, 2);
                double topCm = Math.Round(topPixels * PixelsToCentimeters, 2);

                // Store the conversion results in cells
                // A1: "Left (cm)", B1: value
                // A2: "Top (cm)",  B2: value
                worksheet.Cells["A1"].PutValue("Left (cm)");
                worksheet.Cells["B1"].PutValue(leftCm);
                worksheet.Cells["A2"].PutValue("Top (cm)");
                worksheet.Cells["B2"].PutValue(topCm);

                // Also write the original pixel values for reference
                worksheet.Cells["A4"].PutValue("Left (px)");
                worksheet.Cells["B4"].PutValue(leftPixels);
                worksheet.Cells["A5"].PutValue("Top (px)");
                worksheet.Cells["B5"].PutValue(topPixels);

                // Save the workbook
                string outputPath = "ShapePositionConversion.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Shape position (pixels): Left={leftPixels}, Top={topPixels}");
                Console.WriteLine($"Converted to centimeters: Left={leftCm} cm, Top={topCm} cm");
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
