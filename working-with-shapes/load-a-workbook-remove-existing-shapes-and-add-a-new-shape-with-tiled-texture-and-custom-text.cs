using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Path to the output workbook
        const string outputPath = "output.xlsx";

        try
        {
            // 1. Create a new workbook (or load an existing one)
            Workbook workbook = new Workbook(); // creates an empty XLSX workbook
            Worksheet sheet = workbook.Worksheets[0];

            // 2. Remove all existing shapes from the worksheet
            // Shapes collection must be iterated backwards when removing items
            for (int i = sheet.Shapes.Count - 1; i >= 0; i--)
            {
                sheet.Shapes.RemoveAt(i);
            }

            // 3. Add a new rectangle shape
            // Parameters: upper left row, upper left column, upper left row offset, upper left column offset, width (pixels), height (pixels)
            Shape shape = sheet.Shapes.AddRectangle(2, 1, 0, 0, 300, 150);

            // 4. Configure the shape's fill to use a tiled texture
            shape.Fill.FillType = FillType.Texture;                     // Enable texture fill
            TextureFill texFill = shape.Fill.TextureFill;               // Get the TextureFill object
            texFill.Type = TextureType.BlueTissuePaper;                // Use a built‑in texture type
            texFill.IsTiling = true;                                   // Tile the texture across the shape
            texFill.Transparency = 0.1;                                // Slightly transparent (optional)
            texFill.Scale = 0.8;                                       // Scale the texture (optional)

            // 5. Add custom text to the shape
            shape.Text = "Aspose.Cells Demo";
            shape.Font.Name = "Arial";
            shape.Font.Size = 14;
            shape.Font.Color = Color.DarkBlue;
            shape.Font.IsBold = true;                                   // Set bold style
            shape.TextHorizontalAlignment = TextAlignmentType.Center;   // Horizontal text alignment
            shape.TextVerticalAlignment = TextAlignmentType.Center;     // Vertical text alignment

            // 6. Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.ToString());
        }
    }
}