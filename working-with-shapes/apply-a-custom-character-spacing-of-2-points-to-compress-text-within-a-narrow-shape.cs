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

            // Add a rectangle shape to the worksheet
            Shape shape = sheet.Shapes.AddShape(
                MsoDrawingType.Rectangle, // shape type
                1,    // upper left row
                0,    // upper left column
                0,    // upper left row offset in pixels
                0,    // upper left column offset in pixels
                100,  // height in points
                30    // width in points
            );

            // Set the text that will be displayed inside the shape
            shape.Text = "Compressed Text";

            // Aspose.Cells does not expose a direct character spacing property for shape text.
            // If custom spacing is required, consider using a different approach or library.

            // Save the workbook
            string outputFile = "CompressedTextShape.xlsx";
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved to {outputFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}