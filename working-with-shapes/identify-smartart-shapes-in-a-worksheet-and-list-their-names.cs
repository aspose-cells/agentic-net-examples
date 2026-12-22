using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Iterate through each worksheet in the workbook
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Console.WriteLine($"Worksheet: {sheet.Name}");

                // Iterate through all shapes on the worksheet
                foreach (Shape shape in sheet.Shapes)
                {
                    try
                    {
                        // Check if the shape is a SmartArt object (using IsSmartArt property)
                        if (shape.IsSmartArt)
                        {
                            // Output the name of the SmartArt shape
                            Console.WriteLine($"SmartArt Name: {shape.Name}");
                        }
                    }
                    catch (Exception shapeEx)
                    {
                        // Handle any unexpected errors while processing a shape
                        Console.WriteLine($"Error processing shape \"{shape.Name}\": {shapeEx.Message}");
                    }
                }
            }
        }
        catch (Exception ex)
        {
            // Catch any unexpected errors during processing
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}