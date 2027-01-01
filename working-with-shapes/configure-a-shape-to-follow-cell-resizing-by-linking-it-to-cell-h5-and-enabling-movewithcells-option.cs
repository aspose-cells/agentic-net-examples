using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkedCellDemo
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

                // Add a rectangle shape that initially covers cell H5
                // Row and column indexes are zero‑based, so H5 => row 4, column 7
                int upperLeftRow = 4;      // Row 5 (zero‑based)
                int upperLeftColumn = 7;   // Column H (zero‑based)
                int top = 0;               // Pixel offset from the top of the row
                int left = 0;              // Pixel offset from the left of the column
                int height = 50;           // Height in pixels
                int width = 100;           // Width in pixels

                Shape rectangle = worksheet.Shapes.AddRectangle(
                    upperLeftRow, top,
                    upperLeftColumn, left,
                    height, width);

                // Link the shape to cell H5 so its value can be read/written via the cell
                rectangle.LinkedCell = "$H$5";

                // Make the shape move and resize together with the linked cell
                rectangle.Placement = PlacementType.MoveAndSize;

                // Optional: give the shape a visible fill and line so it can be seen
                rectangle.Fill.SolidFill.Color = System.Drawing.Color.LightBlue;
                rectangle.Line.Weight = 1.5;
                rectangle.Line.DashStyle = MsoLineDashStyle.Solid;

                // Save the workbook
                string outputPath = "ShapeLinkedCellDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The rectangle shape is linked to cell H5 and will move/size with the cell.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}