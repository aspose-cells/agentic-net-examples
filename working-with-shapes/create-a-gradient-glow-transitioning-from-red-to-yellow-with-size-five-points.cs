using System;
using System.Drawing;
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
            Worksheet sheet = workbook.Worksheets[0];

            // Add a rectangle shape to the worksheet
            // Parameters: upperLeftRow, upperLeftColumn, upperLeftRowOffset, upperLeftColumnOffset, height, width
            Shape rect = sheet.Shapes.AddRectangle(2, 0, 0, 0, 150, 300);

            // ---- Configure Gradient Fill (Red to Yellow) ----
            rect.Fill.FillType = FillType.Gradient;
            // Apply a two‑color linear gradient from Red to Yellow (horizontal direction)
            rect.Fill.SetTwoColorGradient(Color.Red, Color.Yellow, GradientStyleType.Horizontal, 0);

            // ---- Configure Glow Effect ----
            GlowEffect glow = rect.Glow;
            glow.Size = 5; // size in points
            CellsColor glowColor = workbook.CreateCellsColor();
            glowColor.Color = Color.Yellow; // use the end color of the gradient
            glow.Color = glowColor;
            glow.Transparency = 0.0; // fully opaque

            // Save the workbook to a file
            string outputPath = "GradientGlowDemo.xlsx";

            // Ensure the directory exists (prevents FileNotFoundException for invalid paths)
            string outputDir = System.IO.Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !System.IO.Directory.Exists(outputDir))
            {
                System.IO.Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}