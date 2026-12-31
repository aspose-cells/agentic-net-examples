using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Initialize a new workbook
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Add a rectangle shape to demonstrate the shadow effect
        // Parameters: upper left row, upper left column, upper left offsetX, offsetY, width, height
        Shape shape = worksheet.Shapes.AddRectangle(1, 0, 1, 0, 200, 100);

        // Access the shadow effect of the shape
        ShadowEffect shadow = shape.ShadowEffect;

        // Create a CellsColor object and set its ARGB value to (255, 128, 0, 0)
        CellsColor shadowColor = workbook.CreateCellsColor();
        shadowColor.Color = Color.FromArgb(255, 128, 0, 0); // Fully opaque, medium red

        // Apply the color to the shadow
        shadow.Color = shadowColor;

        // Set the transparency to 30% (0.3)
        shadow.Transparency = 0.3;

        // Optional: set other shadow properties for better visibility
        shadow.Angle = 45;          // Light direction
        shadow.Blur = 20;           // Blur amount
        shadow.Distance = 10;       // Distance from the shape
        shadow.Size = 1.0;          // Size multiplier

        // Save the workbook
        string outputPath = "ShadowEffect_ARGB_30PercentTransparency.xlsx";
        workbook.Save(outputPath);

        Console.WriteLine($"Workbook saved to '{outputPath}'.");
        Console.WriteLine("Shadow color set to ARGB(255,128,0,0) with 30% transparency.");
    }
}