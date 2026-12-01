// Title: Add a rectangle shape to a worksheet at a specific cell with pixel offsets and verify its position using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add rectangle shape to worksheet at row 2 column 3 with pixel offset | how to set shape top‑left corner in pixels on an Aspose.Cells worksheet | validate shape coordinates after inserting shape in an Aspose.Cells workbook | retrieve UpperLeftRow and Top properties of a shape in Aspose.Cells C# | save workbook after positioning a shape with pixel precision using Aspose.Cells
// Tags: add rectangle shape with pixel offset Aspose.Cells | verify shape UpperLeftRow UpperLeftColumn Aspose.Cells | retrieve shape pixel dimensions Aspose.Cells | set shape top left corner pixels Aspose.Cells | save workbook after shape positioning Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a new workbook, adds a rectangle shape to the first worksheet at a given row and column with specific pixel top and left offsets, outputs the shape's actual row, column, top, left, height, and width, checks that these values match the requested placement, and saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Desired top‑left corner in cell coordinates and pixel offsets
            int targetRow = 2;          // zero‑based row index
            int targetColumn = 3;       // zero‑based column index
            int pixelTop = 15;          // vertical offset within the cell (pixels)
            int pixelLeft = 30;         // horizontal offset within the cell (pixels)

            // Desired shape size in pixels
            int shapeHeight = 80;
            int shapeWidth = 120;

            // Add a rectangle shape at the specified location
            ShapeCollection shapes = worksheet.Shapes;
            Shape rectangle = shapes.AddRectangle(
                targetRow,      // upper left row
                pixelTop,       // vertical offset (pixels)
                targetColumn,   // upper left column
                pixelLeft,      // horizontal offset (pixels)
                shapeHeight,    // height (pixels)
                shapeWidth);    // width (pixels)

            // Output the shape's actual placement properties
            Console.WriteLine("Shape added:");
            Console.WriteLine($"UpperLeftRow    = {rectangle.UpperLeftRow}");
            Console.WriteLine($"UpperLeftColumn = {rectangle.UpperLeftColumn}");
            Console.WriteLine($"Top (pixels)    = {rectangle.Top}");
            Console.WriteLine($"Left (pixels)   = {rectangle.Left}");
            Console.WriteLine($"Height (pixels) = {rectangle.Height}");
            Console.WriteLine($"Width (pixels)  = {rectangle.Width}");

            // Validate that the shape is positioned as requested
            bool placementIsCorrect =
                rectangle.UpperLeftRow == targetRow &&
                rectangle.UpperLeftColumn == targetColumn &&
                rectangle.Top == pixelTop &&
                rectangle.Left == pixelLeft;

            Console.WriteLine("Placement validation: " + (placementIsCorrect ? "PASS" : "FAIL"));

            // Save the workbook to disk
            string outputPath = "ShapePlacementDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to: {Path.GetFullPath(outputPath)}");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
