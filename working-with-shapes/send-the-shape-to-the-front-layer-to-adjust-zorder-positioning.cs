using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Define input and output file paths
            string inputPath = @"C:\Input\Sample.xlsx";
            string outputPath = @"C:\Output\Sample_Modified.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Ensure the output directory exists
            string? outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Get the collection of shapes on the worksheet
            ShapeCollection shapes = sheet.Shapes;

            // Example: bring the first shape to the front layer
            if (shapes.Count > 0)
            {
                try
                {
                    // Retrieve the shape (by index or by name)
                    Shape shape = shapes[0]; // or shapes["MyShapeName"]

                    // Adjust Z‑order to bring the shape to the front
                    // In Aspose.Cells, a lower ZOrderPosition value places the shape behind others,
                    // so we set it to the maximum existing position + 1 to bring it to front.
                    int maxZ = 0;
                    foreach (Shape s in shapes)
                    {
                        if (s.ZOrderPosition > maxZ)
                            maxZ = s.ZOrderPosition;
                    }
                    shape.ZOrderPosition = maxZ + 1;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing shape: {ex.Message}");
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}