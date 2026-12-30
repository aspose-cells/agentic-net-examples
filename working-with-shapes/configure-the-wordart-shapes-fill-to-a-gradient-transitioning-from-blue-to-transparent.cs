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

            // Add a WordArt shape
            // Parameters: style, text, topRow, top, leftColumn, left, height, width
            Shape wordArt = worksheet.Shapes.AddWordArt(
                PresetWordArtStyle.WordArtStyle1,
                "Gradient WordArt",
                5,   // topRow
                5,   // top (pixel offset)
                5,   // leftColumn
                5,   // left (pixel offset)
                100, // height (pixels)
                300  // width (pixels)
            );

            // Verify that the shape is indeed WordArt
            if (!wordArt.IsWordArt)
            {
                Console.WriteLine("The created shape is not recognized as WordArt.");
                return;
            }

            // Configure the fill to a gradient from blue to transparent
            FillFormat fill = wordArt.Fill;
            fill.FillType = FillType.Gradient;

            // Define colors
            Color startColor = Color.Blue; // Opaque blue
            Color endColor = Color.FromArgb(0, startColor.R, startColor.G, startColor.B); // Fully transparent

            // Apply a two‑color horizontal gradient
            fill.SetTwoColorGradient(startColor, endColor, GradientStyleType.Horizontal, 1);

            // Optional: remove the outline of the WordArt
            wordArt.HasLine = false;

            // Save the workbook
            string outputPath = "WordArtGradient.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}