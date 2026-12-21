// Title: How to read a shape's absolute pixel position, apply a random offset, and reposition it using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells get shape absolute coordinates LeftToCorner TopToCorner | move Excel shape programmatically with random pixel offset using Aspose.Cells | update shape location after calculating new LeftToCorner and TopToCorner in .NET | add rectangle shape if worksheet has no shapes Aspose.Cells example | save workbook after modifying shape position Aspose.Cells C#
// Tags: Aspose.Cells shape LeftToCorner TopToCorner | Aspose.Cells random shape offset | Aspose.Cells add rectangle shape fallback | Aspose.Cells save workbook after shape reposition | Aspose.Cells .xlsx shape manipulation C#

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePositionUpdater
{
    // The example loads an Excel workbook (creating a sample file with a rectangle shape when none exists), reads the first shape's absolute LeftToCorner and TopToCorner pixel coordinates, generates a random offset between -30 and +30 pixels, adjusts the coordinates while keeping them non‑negative, assigns the new values back to the shape, and saves the workbook with the updated shape position.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Ensure the input workbook exists; if not, create one with a sample shape
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(inputPath)}'.");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Verify that the worksheet contains at least one shape
                if (worksheet.Shapes.Count == 0)
                {
                    Console.WriteLine("No shapes found in the worksheet. Adding a default rectangle shape.");
                    // Add a rectangle shape as a fallback
                    // Parameters: upper left row, upper left column, top offset, left offset, height, width
                    Shape rect = worksheet.Shapes.AddRectangle(2, 2, 0, 0, 100, 150);
                    Console.WriteLine($"Added rectangle shape named '{rect.Name}'.");
                }

                // Retrieve the first shape (index 0)
                Shape shape = worksheet.Shapes[0];

                // Get the current absolute position (in pixels) relative to the worksheet's top-left corner
                int originalLeft = shape.LeftToCorner;
                int originalTop = shape.TopToCorner;

                Console.WriteLine($"Original Shape Position - LeftToCorner: {originalLeft}, TopToCorner: {originalTop}");

                // Generate random offsets between -30 and +30 pixels
                Random rnd = new Random();
                int offsetX = rnd.Next(-30, 31);
                int offsetY = rnd.Next(-30, 31);

                Console.WriteLine($"Random Offsets - X: {offsetX}, Y: {offsetY}");

                // Compute new positions, ensuring they stay non‑negative
                int newLeft = Math.Max(0, originalLeft + offsetX);
                int newTop = Math.Max(0, originalTop + offsetY);

                // Update the shape's location
                shape.LeftToCorner = newLeft;
                shape.TopToCorner = newTop;

                Console.WriteLine($"Updated Shape Position - LeftToCorner: {shape.LeftToCorner}, TopToCorner: {shape.TopToCorner}");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with updated shape at '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Add a rectangle shape
                // Parameters: upper left row, upper left column, top offset, left offset, height, width
                Shape rectangle = ws.Shapes.AddRectangle(1, 1, 0, 0, 80, 120);
                rectangle.Name = "SampleRectangle";
                rectangle.AlternativeText = "Demo rectangle shape";

                // Optionally set some visual properties
                rectangle.Line.Weight = 2;
                rectangle.Line.DashStyle = MsoLineDashStyle.Solid;
                rectangle.Fill.SolidFill.Color = Color.LightBlue;

                // Save the workbook
                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
