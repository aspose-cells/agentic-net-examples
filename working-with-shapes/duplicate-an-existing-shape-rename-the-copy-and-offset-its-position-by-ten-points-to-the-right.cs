using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace DuplicateShapeExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add an initial rectangle shape to the worksheet
                // Parameters: topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
                Shape originalShape = worksheet.Shapes.AddRectangle(
                    2,   // topRow (0‑based)
                    0,   // top offset in pixels
                    2,   // leftColumn (0‑based)
                    0,   // left offset in pixels
                    100, // height in pixels
                    200  // width in pixels
                );

                // Give the original shape a recognizable name
                originalShape.Name = "OriginalRectangle";

                // Retrieve the original shape's position parameters
                int origRow = originalShape.UpperLeftRow;
                int origTop = originalShape.Top;
                int origCol = originalShape.UpperLeftColumn;
                int origLeft = originalShape.Left;

                // Duplicate the shape using AddCopy.
                // The new shape will be placed at the same cell location but shifted 10 pixels to the right.
                Shape copiedShape = worksheet.Shapes.AddCopy(
                    originalShape,
                    origRow,
                    origTop,
                    origCol,
                    origLeft + 10 // offset by 10 pixels
                );

                // Rename the copied shape
                copiedShape.Name = "CopiedRectangle";

                // Change fill color to differentiate the copy
                copiedShape.Fill.SolidFill.Color = Color.LightGreen;

                // Save the workbook to a file
                string outputPath = "DuplicatedShape.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Original shape name: {originalShape.Name}");
                Console.WriteLine($"Copied shape name: {copiedShape.Name}");
                Console.WriteLine($"Original left offset: {origLeft}");
                Console.WriteLine($"Copied left offset: {copiedShape.Left}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while duplicating the shape:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}