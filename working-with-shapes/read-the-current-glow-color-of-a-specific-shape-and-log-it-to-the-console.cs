using Aspose.Cells;
using Aspose.Cells.Drawing;
using System;
using System.Drawing;
using System.IO;
using Microsoft.CSharp.RuntimeBinder;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Get the first worksheet (adjust index if needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Locate the shape by its name (replace "MyShape" with the actual shape name)
            Shape targetShape = null;
            foreach (Shape shape in worksheet.Shapes)
            {
                if (shape.Name == "MyShape")
                {
                    targetShape = shape;
                    break;
                }
            }

            if (targetShape != null)
            {
                try
                {
                    // Use dynamic to access EffectFormat which may not be available in older versions
                    dynamic shapeDyn = targetShape;
                    dynamic glow = shapeDyn.EffectFormat.Glow;

                    // Retrieve the glow color (CellsColor -> System.Drawing.Color)
                    CellsColor cellsColor = glow.Color;
                    Color glowColor = cellsColor.Color;

                    // Output the ARGB components of the glow color to the console
                    Console.WriteLine($"Glow Color - A:{glowColor.A}, R:{glowColor.R}, G:{glowColor.G}, B:{glowColor.B}");
                }
                catch (RuntimeBinderException)
                {
                    Console.WriteLine("Glow effect is not supported in the current Aspose.Cells version.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error accessing glow effect: {ex.Message}");
                }
            }
            else
            {
                Console.WriteLine("Shape not found.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}