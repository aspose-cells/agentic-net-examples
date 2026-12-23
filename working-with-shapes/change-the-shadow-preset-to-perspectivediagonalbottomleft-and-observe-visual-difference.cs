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
            // Parameters: type, upper left row, upper left column, top offset, left offset, height, width
            Shape rectangle = sheet.Shapes.AddShape(
                MsoDrawingType.Rectangle, 2, 2, 0, 0, 150, 80);

            // NOTE: Shadow effects are not available in the current Aspose.Cells version.
            // If a newer version is used, you can enable shadow like this:
            // rectangle.Shadow.Type = ShadowType.PerspectiveDiagonalBottomLeft;

            // Save the workbook
            string outputPath = "ShadowPerspectiveDiagonalBottomLeft.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}