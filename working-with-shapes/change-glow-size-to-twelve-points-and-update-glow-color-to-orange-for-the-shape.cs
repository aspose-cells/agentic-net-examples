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
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a rectangle shape to the worksheet (parameters: upper left row, upper left column, top, left, width, height)
            // Row and column indices are zero‑based.
            Shape shape = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 100);

            // Access the GlowEffect of the shape
            GlowEffect glow = shape.Glow;

            // Set the glow size to 12 points
            glow.Size = 12; // size is measured in points

            // Create an orange CellsColor and assign it to the glow
            CellsColor orangeColor = workbook.CreateCellsColor();
            orangeColor.Color = Color.Orange; // System.Drawing.Color provides predefined orange
            glow.Color = orangeColor;

            // Optionally, set transparency (0 = opaque, 1 = fully transparent)
            glow.Transparency = 0.0; // fully opaque glow

            // Save the workbook to verify the changes
            string outputPath = "GlowShapeDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            Console.WriteLine("Glow size set to 12 points and color set to orange for the shape.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}