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

            // Define the position and size of the line (in pixels)
            // topRow, top, leftColumn, left, height, width
            int topRow = 2;      // Row index where the line starts
            int top = 0;         // Vertical offset from the topRow (pixels)
            int leftColumn = 2;  // Column index where the line starts
            int left = 0;        // Horizontal offset from the leftColumn (pixels)
            int height = 0;      // Height of the line (pixels) – 0 for a horizontal line
            int width = 200;     // Length of the line (pixels)

            // Add the line shape to the worksheet
            LineShape line = worksheet.Shapes.AddLine(topRow, top, leftColumn, left, height, width);

            // Set the line appearance
            line.Placement = PlacementType.FreeFloating;          // Do not move/size with cells
            line.Line.Weight = 2;                                 // Thickness of the line
            line.Line.SolidFill.Color = Color.DarkGray;           // Dark gray color

            // Optional: hide gridlines for better visual of the line
            worksheet.IsGridlinesVisible = false;

            // Save the workbook
            string outputPath = "LineShapeDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}