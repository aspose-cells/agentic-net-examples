// Title: Read a shape’s absolute pixel coordinates, convert them to millimeters, and write the result to a hidden cell using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get shape LeftToCorner and TopToCorner values | convert shape pixel position to millimeters with Aspose.Cells .NET | write data to a hidden Excel cell using Aspose.Cells C# | how to hide cell content programmatically in Aspose.Cells | calculate shape location in mm from pixel coordinates Aspose.Cells
// Tags: read shape absolute position Aspose.Cells | pixel to millimeter conversion Aspose.Cells | write hidden cell Aspose.Cells | shape coordinate conversion .NET | Aspose.Cells shape positioning mm

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePositionToMillimeters
{
    // The example loads (or creates) an Excel workbook, ensures a rectangle shape exists, reads its LeftToCorner and TopToCorner pixel values, converts those values to millimeters using the 25.4 mm/96 DPI factor, formats the result, writes it to a hidden cell (Z100) by setting the font color to match the background, and saves the workbook.
    class Program
    {
        // Conversion factor: 1 pixel = 25.4 mm / DPI (default DPI = 96)
        private const double PixelsToMillimeters = 25.4 / 96.0;

        static void Main(string[] args)
        {
            try
            {
                // Input and output file paths
                const string inputPath = "input.xlsx";
                const string outputPath = "output.xlsx";

                // Load workbook (create a demo workbook if the file does not exist)
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = CreateDemoWorkbook();
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Demo workbook created at '{inputPath}'.");
                }

                // Work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure there is at least one shape
                if (worksheet.Shapes.Count == 0)
                {
                    Console.WriteLine("No shapes found in the worksheet. Adding a demo rectangle shape.");
                    Shape demoShape = worksheet.Shapes.AddRectangle(2, 1, 1, 200, 150, 0);
                    demoShape.Name = "DemoRectangle";
                }

                // Retrieve the first shape (or you could locate by name)
                Shape shape = worksheet.Shapes[0];

                // Read absolute position in pixels
                int leftPixels = shape.LeftToCorner;
                int topPixels = shape.TopToCorner;

                // Convert to millimeters
                double leftMm = leftPixels * PixelsToMillimeters;
                double topMm = topPixels * PixelsToMillimeters;

                // Prepare the result string
                string result = $"Left: {leftMm:F2} mm, Top: {topMm:F2} mm";

                // Write the result to a hidden cell (e.g., Z100)
                const string hiddenCellName = "Z100";
                Cell hiddenCell = worksheet.Cells[hiddenCellName];
                hiddenCell.PutValue(result);

                // Hide the cell content by setting the font color to match the background (as Font.IsHidden is unavailable)
                Style hiddenStyle = hiddenCell.GetStyle();
                hiddenStyle.Font.Color = Color.White; // Assuming a white background
                hiddenCell.SetStyle(hiddenStyle);

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Shape position converted and written to hidden cell '{hiddenCellName}'.");
                Console.WriteLine($"Workbook saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        private static Workbook CreateDemoWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Add some sample data (optional)
            ws.Cells["A1"].PutValue("Demo Workbook");
            ws.Cells["A2"].PutValue("Shape will be added below.");

            // Add a rectangle shape: type, upper left row, upper left column, height (pixels), width (pixels), placement
            Shape rect = ws.Shapes.AddRectangle(2, 1, 1, 200, 150, 0);
            rect.Name = "DemoRectangle";
            rect.LeftToCorner = 120; // example offset from left border in pixels
            rect.TopToCorner = 80;   // example offset from top border in pixels

            return wb;
        }
    }
}
