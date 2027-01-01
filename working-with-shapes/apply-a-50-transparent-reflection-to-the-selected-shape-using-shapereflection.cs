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
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a rectangle shape to the worksheet
            // Parameters: upper left row, upper left column, upper left offsetX, offsetY, height, width (points)
            Shape shape = worksheet.Shapes.AddRectangle(2, 1, 0, 0, 100, 200);

            // Optional visual styling (commented out if not supported in the current API version)
            // shape.Fill.SetSolidColor(Color.LightBlue);
            // shape.Line.Color = Color.DarkBlue;

            // Apply a custom reflection effect with 50% transparency
            ReflectionEffect reflection = shape.Reflection;
            reflection.Type = ReflectionEffectType.Custom;   // Enable custom settings
            reflection.Transparency = 0.5;                  // 50% transparent
            reflection.Size = 80;                           // Size of the reflection (percentage)
            reflection.Blur = 5;                            // Blur radius (points)
            reflection.Distance = 10;                       // Distance from the shape (points)
            reflection.Direction = 90;                      // Direction of the gradient ramp (degrees)
            reflection.FadeDirection = 90;                  // Fade direction (degrees)
            reflection.RotWithShape = true;                 // Rotate reflection with the shape

            // Save the workbook
            string outputPath = "ShapeWithReflection.xlsx";

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}