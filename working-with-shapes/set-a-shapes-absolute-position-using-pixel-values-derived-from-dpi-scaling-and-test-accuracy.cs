// Title: Set a shape's absolute pixel position in an Excel worksheet using DPI scaling with Aspose.Cells for .NET
// Common Searches: how to position an Aspose.Cells shape using pixel coordinates in C# | convert inches to pixels for shape placement in an Aspose.Cells workbook | set LeftToCorner and TopToCorner properties based on DPI in Aspose.Cells | C# example of absolute shape positioning in Excel with Aspose.Cells | verify shape pixel location after applying DPI scaling in Aspose.Cells
// Tags: pixel positioning of shapes Aspose.Cells | LeftToCorner TopToCorner properties C# | convert inches to pixels DPI Aspose.Cells | absolute shape coordinates Excel workbook | rectangle shape placement Aspose.Cells .NET | shape location verification Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The sample calculates pixel offsets from inch measurements using a 96 DPI factor, adds a rectangle shape to a workbook, assigns the computed pixel values to the shape's LeftToCorner and TopToCorner properties, checks that the values were applied correctly, and saves the workbook as ShapePositionDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Determine DPI scaling factor (standard screen DPI = 96).
            // -----------------------------------------------------------------
            double dpi = 96.0;
            Console.WriteLine($"Current DPI: {dpi}");

            // -----------------------------------------------------------------
            // 2. Define the desired absolute position in inches.
            // -----------------------------------------------------------------
            double leftInches = 1.5; // 1.5 inches from the left edge of the worksheet
            double topInches  = 2.0; // 2.0 inches from the top edge of the worksheet

            // Convert inches to pixels using the DPI value.
            int leftPixels = (int)Math.Round(leftInches * dpi);
            int topPixels  = (int)Math.Round(topInches  * dpi);

            Console.WriteLine($"Target position: {leftInches}\" left, {topInches}\" top");
            Console.WriteLine($"Converted to pixels: {leftPixels} (left), {topPixels} (top)");

            // -----------------------------------------------------------------
            // 3. Create a workbook and add a rectangle shape.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // AddRectangle(topRow, topOffset, leftColumn, leftOffset, height, width)
            // Using row 1, column 1 as the anchor cell; offsets are 0.
            Shape rectangle = worksheet.Shapes.AddRectangle(1, 0, 1, 0, 100, 200);

            // -----------------------------------------------------------------
            // 4. Apply absolute pixel positioning.
            // -----------------------------------------------------------------
            rectangle.LeftToCorner = leftPixels; // horizontal offset from worksheet left border
            rectangle.TopToCorner  = topPixels;  // vertical offset from worksheet top border

            // -----------------------------------------------------------------
            // 5. Verify that the values were applied correctly.
            // -----------------------------------------------------------------
            bool leftMatches = rectangle.LeftToCorner == leftPixels;
            bool topMatches  = rectangle.TopToCorner  == topPixels;

            Console.WriteLine($"Shape.LeftToCorner = {rectangle.LeftToCorner} (expected {leftPixels}) => {(leftMatches ? "OK" : "MISMATCH")}");
            Console.WriteLine($"Shape.TopToCorner  = {rectangle.TopToCorner} (expected {topPixels}) => {(topMatches ? "OK" : "MISMATCH")}");

            // -----------------------------------------------------------------
            // 6. Save the workbook for visual inspection.
            // -----------------------------------------------------------------
            string outputPath = "ShapePositionDemo.xlsx";

            // Ensure the directory exists (useful if a path is provided).
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
