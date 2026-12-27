using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Add a rectangle auto shape.
            // Parameters: AutoShapeType, upper left row, upper left column, top offset, left offset, height, width
            Shape shape = sheet.Shapes.AddAutoShape(
                AutoShapeType.Rectangle, // shape type
                2,   // upper left row (zero‑based)
                1,   // upper left column (zero‑based)
                0,   // top offset in points
                0,   // left offset in points
                100, // height in points
                200  // width in points
            );

            // Optional: set visible text inside the shape
            shape.Text = "Hover over me";

            // Embed a tooltip comment using the AlternativeText property.
            // This text is shown when the mouse hovers over the shape in Excel.
            shape.AlternativeText = "This is a tooltip comment displayed on mouse hover.";

            // Optional: set the Title property (some viewers also display this as a tooltip)
            shape.Title = "Sample Shape";

            // Save the workbook to a file
            string outputPath = "ShapeWithTooltip.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}