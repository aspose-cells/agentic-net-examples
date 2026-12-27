using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class ToggleShapeGlow
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Load existing workbook or create a new one if the file is missing.
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook(); // creates a default workbook
                // Add a demo shape so that the glow toggle has something to work with.
                Worksheet sheet = workbook.Worksheets[0];
                Shape demoShape = sheet.Shapes.AddShape(MsoDrawingType.Rectangle, 1, 1, 100, 100, 200, 200);
                demoShape.Name = "DemoShape";
            }

            // Work with the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Ensure there is at least one shape.
            if (worksheet.Shapes.Count == 0)
            {
                Console.WriteLine("No shapes found in the worksheet.");
                workbook.Save(outputPath);
                return;
            }

            Shape shape = worksheet.Shapes[0];

            // Attempt to toggle the glow effect using dynamic binding.
            // This avoids compile‑time dependencies on EffectFormat/Glow which may not exist
            // in older Aspose.Cells versions.
            try
            {
                dynamic dynShape = shape;
                dynamic effectFormat = dynShape.EffectFormat;
                dynamic glow = effectFormat.Glow;

                // Toggle glow visibility.
                if (glow.Size > 0f)
                {
                    glow.Size = 0f; // Hide glow
                }
                else
                {
                    glow.Size = 5f; // Show glow with a default size
                    // Set a default color if none is defined.
                    if (glow.Color == null || glow.Color.IsEmpty)
                    {
                        glow.Color = Color.Yellow;
                    }
                }
            }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
                Console.WriteLine("Glow effect is not supported in the current Aspose.Cells version.");
            }

            // Save the workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}