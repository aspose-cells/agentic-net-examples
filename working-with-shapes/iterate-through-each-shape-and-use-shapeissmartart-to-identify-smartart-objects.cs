using Aspose.Cells;
using Aspose.Cells.Drawing;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load an existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Iterate through all shapes in the worksheet
            foreach (Shape shape in sheet.Shapes)
            {
                // Identify SmartArt objects using the IsSmartArt property
                if (shape.IsSmartArt)
                {
                    // Retrieve the shape's index within the collection
                    int shapeIndex = sheet.Shapes.IndexOf(shape);
                    Console.WriteLine($"SmartArt found: Name = {shape.Name}, Index = {shapeIndex}");
                }
            }

            // Save the workbook (no modifications made in this example)
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            // Handle any runtime errors gracefully
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}