using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Expect at least the input workbook path.
        if (args.Length < 1)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> [output.xlsx]");
            return;
        }

        string inputPath = args[0];
        string outputPath = args.Length > 1 ? args[1] : "output_with_shadows.xlsx";

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);

            // Determine how many worksheets to process (maximum 10).
            int worksheetsToProcess = Math.Min(10, workbook.Worksheets.Count);

            for (int wsIndex = 0; wsIndex < worksheetsToProcess; wsIndex++)
            {
                Worksheet worksheet = workbook.Worksheets[wsIndex];
                ShapeCollection shapes = worksheet.Shapes;

                Console.WriteLine($"Processing Worksheet {wsIndex} (\"{worksheet.Name}\") - {shapes.Count} shape(s) found.");

                for (int shapeIndex = 0; shapeIndex < shapes.Count; shapeIndex++)
                {
                    Shape shape = shapes[shapeIndex];

                    // Access the shadow effect of the shape.
                    ShadowEffect shadow = shape.ShadowEffect;

                    // Apply identical shadow settings.
                    // Use a custom preset so that individual properties are respected.
                    shadow.PresetType = PresetShadowType.Custom;
                    shadow.Distance = 10;          // Distance in points (0‑200).
                    shadow.Blur = 5;               // Blur radius in points.
                    shadow.Angle = 45;             // Angle in degrees.
                    shadow.Transparency = 0.4;     // 40% transparent (0.0‑1.0).

                    // Define a semi‑transparent black color for the shadow.
                    CellsColor shadowColor = workbook.CreateCellsColor();
                    // ARGB format: Alpha (0‑255) << 24 | Red << 16 | Green << 8 | Blue
                    shadowColor.Argb = (128 << 24) | (0 << 16) | (0 << 8) | 0; // 50% opaque black
                    shadow.Color = shadowColor;

                    Console.WriteLine($"  Shape {shapeIndex}: Type={shape.Type}, Name=\"{shape.Name}\" - shadow applied.");
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}