using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;   // Required for Shape class

namespace ShapePathComparison
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                const string inputPath = "Input.xlsx";
                const string outputPath = "Output.xlsx";

                // Verify that the input workbook exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found.");
                    return;
                }

                // Load an existing workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one shape
                if (sheet.Shapes.Count == 0)
                {
                    Console.WriteLine("No shapes found on the worksheet.");
                    return;
                }

                // Retrieve the first shape
                Shape shape = sheet.Shapes[0];

                // Store original geometry (width & height)
                double originalWidth = shape.Width;
                double originalHeight = shape.Height;

                // ----- Modify the shape geometry -----
                // Example: change the shape to a rectangle of 100x50 points
                shape.Width = 100;
                shape.Height = 50;

                // Retrieve the updated geometry
                double updatedWidth = shape.Width;
                double updatedHeight = shape.Height;

                // Compare original and updated geometry
                bool geometryChanged = !originalWidth.Equals(updatedWidth) || !originalHeight.Equals(updatedHeight);

                // Output the comparison result
                if (geometryChanged)
                {
                    Console.WriteLine("Geometry has changed.");
                    Console.WriteLine($"Original Size:  Width={originalWidth}, Height={originalHeight}");
                    Console.WriteLine($"Updated Size:   Width={updatedWidth}, Height={updatedHeight}");
                }
                else
                {
                    Console.WriteLine("Geometry remains unchanged.");
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook with the modified shape
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}