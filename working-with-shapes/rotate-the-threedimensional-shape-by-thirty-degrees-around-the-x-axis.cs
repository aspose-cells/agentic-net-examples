using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Add a rectangle shape to the worksheet
                Shape shape = sheet.Shapes.AddShape(
                    MsoDrawingType.Rectangle, // shape type
                    1,    // upper left row
                    1,    // upper left column
                    0,    // upper left row offset in pixels
                    0,    // upper left column offset in pixels
                    150,  // width in pixels
                    100   // height in pixels
                );

                try
                {
                    // Enable 3‑D formatting (Depth property may not be available in older versions)
                    // shape.ThreeDFormat.Depth = 5; // Uncomment if Depth is supported
                    shape.ThreeDFormat.RotationX = 30; // Rotate around X axis
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"3‑D formatting error: {ex.Message}");
                }

                // Define output file path
                string outputPath = "RotatedShape.xlsx";

                // Ensure the output directory exists (if any)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}