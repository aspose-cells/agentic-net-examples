// Title: Apply a uniform yellow glow to all Excel shapes whose name includes 'Important' using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set glow effect on shapes with specific name | How to add yellow glow to Excel shapes containing Important with .NET | Programmatically change shape glow size and transparency in Aspose.Cells | Filter shapes by name and apply visual effect in a C# workbook | Apply uniform glow to multiple shapes in an Excel file using Aspose.Cells
// Tags: Aspose.Cells shape glow effect | apply glow to shapes by name | set glow color size transparency C# | filter Excel shapes by name Aspose.Cells | uniform visual effect multiple shapes

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

// The C# program loads an Excel workbook, defines a yellow glow (size 10 points, 50% transparency), iterates through every worksheet and its shapes, and applies the glow to each shape whose Name contains the word "Important" (case‑insensitive). After updating the GlowEffect properties, the workbook is saved with the visual changes.
class Program
{
    static void Main(string[] args)
    {
        // Paths for input and output workbooks
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Load the workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook '{inputPath}': {ex.Message}");
            return;
        }

        // Define uniform glow settings
        Color glowColor = Color.Yellow;   // Desired glow color
        double glowSize = 10;             // Radius in points
        double glowTransparency = 0.5;    // 0 = opaque, 1 = fully transparent

        // Iterate through all worksheets and their shapes
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            ShapeCollection shapes = sheet.Shapes;
            for (int i = 0; i < shapes.Count; i++)
            {
                Shape shape = shapes[i];

                // Check if the shape's name contains "Important" (case‑insensitive)
                if (!string.IsNullOrEmpty(shape.Name) &&
                    shape.Name.IndexOf("Important", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    try
                    {
                        // Access the GlowEffect object
                        GlowEffect glow = shape.Glow;

                        // Set glow color
                        CellsColor cellsColor = workbook.CreateCellsColor();
                        cellsColor.Color = glowColor;
                        glow.Color = cellsColor;

                        // Set size and transparency
                        glow.Size = glowSize;
                        glow.Transparency = glowTransparency;

                        Console.WriteLine($"Glow applied to shape '{shape.Name}' on sheet '{sheet.Name}'.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to apply glow to shape '{shape.Name}': {ex.Message}");
                    }
                }
            }
        }

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}
