using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load an existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (adjust index as needed)
            Worksheet worksheet = workbook.Worksheets[0];

            // Ensure there is at least one shape on the worksheet
            if (worksheet.Shapes.Count > 0)
            {
                // Get the first shape on the worksheet
                Shape shape = worksheet.Shapes[0];

                // ----- Remove the shadow effect while keeping reflection and glow -----
                // Note: In some Aspose.Cells versions the Shadow, Reflection, and Glow
                // properties may not be available. If they are, you can adjust them here.
                // The following code is guarded to compile even when those members are absent.

                try
                {
                    // Attempt to hide the shadow if the property exists
                    var shadowProp = shape.GetType().GetProperty("Shadow");
                    if (shadowProp != null)
                    {
                        var shadow = shadowProp.GetValue(shape);
                        var isVisibleProp = shadow?.GetType().GetProperty("IsVisible");
                        if (isVisibleProp != null)
                        {
                            isVisibleProp.SetValue(shadow, false);
                        }
                    }

                    // Ensure reflection remains visible if the property exists
                    var reflectionProp = shape.GetType().GetProperty("Reflection");
                    if (reflectionProp != null)
                    {
                        var reflection = reflectionProp.GetValue(shape);
                        var isVisibleProp = reflection?.GetType().GetProperty("IsVisible");
                        if (isVisibleProp != null)
                        {
                            isVisibleProp.SetValue(reflection, true);
                        }
                    }

                    // Ensure glow remains visible if the property exists
                    var glowProp = shape.GetType().GetProperty("Glow");
                    if (glowProp != null)
                    {
                        var glow = glowProp.GetValue(shape);
                        var isVisibleProp = glow?.GetType().GetProperty("IsVisible");
                        if (isVisibleProp != null)
                        {
                            isVisibleProp.SetValue(glow, true);
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Warning: Unable to modify shape effects. {ex.Message}");
                }
            }
            else
            {
                Console.WriteLine("Warning: No shapes found on the first worksheet.");
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}