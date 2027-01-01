using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths.
        // If an input path is supplied as the first argument, use it; otherwise create a new workbook.
        string inputPath = args.Length > 0 ? args[0] : null;
        string outputPath = args.Length > 1 ? args[1] : "UniformShadowOffsetResult.xlsx";

        // Uniform shadow offset distance in points.
        const double uniformDistance = 10.0;

        try
        {
            Workbook workbook;

            if (!string.IsNullOrEmpty(inputPath))
            {
                // Verify that the input file exists before loading.
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook instead.");
                    workbook = new Workbook();
                }
                else
                {
                    // Load existing workbook.
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
            }
            else
            {
                // Create a new workbook with a sample shape for demonstration.
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleSheet";

                // Add a sample rectangle shape.
                ws.Shapes.AddRectangle(1, 0, 1, 0, 100, 80);
                Console.WriteLine("Created a new workbook with a sample rectangle shape.");
            }

            // Iterate through all worksheets.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                ShapeCollection shapes = sheet.Shapes;
                Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {shapes.Count} shape(s).");

                // Apply uniform shadow offset to each shape.
                for (int i = 0; i < shapes.Count; i++)
                {
                    try
                    {
                        Shape shape = shapes[i];
                        ShadowEffect shadow = shape.ShadowEffect;

                        // Use a preset that makes the shadow visible.
                        shadow.PresetType = PresetShadowType.OffsetDiagonalBottomRight;

                        // Apply the uniform distance.
                        shadow.Distance = uniformDistance;

                        // Optional visual tweaks.
                        shadow.Transparency = 0.3; // 30% transparent
                        shadow.Blur = 5;          // Slight blur
                        shadow.Angle = 45;        // 45 degrees

                        Console.WriteLine(
                            $"Shape {i} (Type={shape.Type}, Name=\"{shape.Name}\") - Shadow Distance set to {uniformDistance} points.");
                    }
                    catch (Exception shapeEx)
                    {
                        Console.Error.WriteLine($"Error processing shape index {i} on sheet \"{sheet.Name}\": {shapeEx.Message}");
                    }
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved with uniform shadow offsets to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}