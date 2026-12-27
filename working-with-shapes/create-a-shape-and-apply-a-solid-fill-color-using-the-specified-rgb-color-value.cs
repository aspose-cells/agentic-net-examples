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

            // Add a rectangle shape to the worksheet
            // Parameters: upper left row, row offset (pixels), upper left column, column offset (pixels), height (pixels), width (pixels)
            Shape rectangle = worksheet.Shapes.AddRectangle(1, 0, 1, 0, 100, 200);

            // Set the fill type to solid
            rectangle.Fill.FillType = FillType.Solid;

            // Define the RGB color you want to apply (example: R=128, G=64, B=192)
            int red = 128;
            int green = 64;
            int blue = 192;

            // Apply the solid fill color
            rectangle.Fill.SolidFill.Color = Color.FromArgb(red, green, blue);

            // Optional: set transparency (0 = fully opaque, 1 = fully transparent)
            rectangle.Fill.Transparency = 0.0;

            // Save the workbook to a file
            string outputFile = "ShapeWithSolidFill.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}