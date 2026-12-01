// Title: Get absolute X and Y pixel coordinates of a shape anchored at cell F5 using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get absolute pixel position of a shape anchored to cell F5 | How to read LeftToCorner and TopToCorner values of a rectangle shape in Excel with Aspose.Cells | Retrieve shape coordinates in pixels from worksheet top‑left corner using Aspose.Cells .NET | C# example for obtaining X and Y location of a shape after adding it to a worksheet | Aspose.Cells get shape position relative to worksheet origin
// Tags: shape lefttocorner property c# | shape topcorner pixel position aspose.cells | rectangle shape anchored cell f5 aspose | absolute shape coordinates worksheet aspose | c# aspose.cells shape position example

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The sample creates a workbook, adds a rectangle shape anchored at cell F5, and uses the Shape.LeftToCorner and Shape.TopToCorner properties to obtain the shape's absolute X and Y pixel coordinates relative to the worksheet's top‑left corner. The coordinates are logged to the console and the workbook is saved.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the cell where the shape will be anchored (F5)
            // Row and column indexes are zero‑based: F = column 5, 5 = row 4
            int anchorRow = 4;      // Row 5 in Excel (zero‑based)
            int anchorColumn = 5;   // Column F in Excel (zero‑based)

            // Add a rectangle shape anchored at F5.
            // Parameters: upperLeftRow, upperLeftColumn, upperLeftRowOffset, upperLeftColumnOffset, width, height
            RectangleShape rectangle = worksheet.Shapes.AddRectangle(
                anchorRow,          // upper left row
                anchorColumn,       // upper left column
                0,                  // row offset (pixels)
                0,                  // column offset (pixels)
                150,                // width (pixels)
                80);                // height (pixels)

            // Retrieve the shape instance (RectangleShape derives from Shape)
            Shape shape = rectangle;

            // The absolute position of the shape relative to the worksheet's top‑left corner
            // is given by the LeftToCorner (X) and TopToCorner (Y) properties (pixels).
            int absoluteX = shape.LeftToCorner;
            int absoluteY = shape.TopToCorner;

            // Log the coordinates
            Console.WriteLine("Shape anchored at cell F5 has absolute position:");
            Console.WriteLine($"X (pixels from left border) = {absoluteX}");
            Console.WriteLine($"Y (pixels from top border)  = {absoluteY}");

            // Optionally, save the workbook to verify the shape exists
            string outputPath = "ShapePositionDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
