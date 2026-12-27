using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet in the workbook
            Worksheet worksheet = workbook.Worksheets[0];

            // Apply a visual indicator to each shape (e.g., blue line) in the worksheet
            foreach (Shape shape in worksheet.Shapes)
            {
                try
                {
                    // Set the shape's line color to blue and increase its weight for visibility
                    shape.LineFormat.ForeColor = Color.Blue;
                    shape.LineFormat.Weight = 2;
                }
                catch (Exception shapeEx)
                {
                    Console.WriteLine($"Failed to modify shape '{shape.Name}': {shapeEx.Message}");
                }
            }

            // Save the modified workbook to the output path
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}