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
                string inputPath = "input.xlsx";
                string outputPath = "output.xlsx";

                // Verify that the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Specify the shape index to modify
                int shapeIndex = 0;

                // Ensure the shape index is valid
                if (shapeIndex < 0 || shapeIndex >= worksheet.Shapes.Count)
                {
                    Console.WriteLine($"Shape index {shapeIndex} is out of range.");
                    return;
                }

                Shape shape = worksheet.Shapes[shapeIndex];

                try
                {
                    // Enable tiling for the shape's texture fill
                    // The TextureFill object is obtained via the read‑only property and can be configured directly.
                    shape.Fill.TextureFill.IsTiling = true;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to modify texture fill: {ex.Message}");
                    return;
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}