using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapePositionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Add a rectangle shape anchored at cell F5.
                //    Row and column indexes are zero‑based, so F5 => row 4, column 5.
                //    Offsets (upperLeftRowOffset, upperLeftColumnOffset) are set to 0.
                //    Width = 120 pixels, Height = 60 pixels.
                // -----------------------------------------------------------------
                int anchorRow = 4;      // F5 row (zero‑based)
                int anchorColumn = 5;   // F5 column (zero‑based)
                Shape shape = worksheet.Shapes.AddRectangle(
                    anchorRow,          // upper left row
                    anchorColumn,       // upper left column
                    0,                  // upper left row offset (pixels)
                    0,                  // upper left column offset (pixels)
                    120,                // width (pixels)
                    60);                // height (pixels)

                // Optionally give the shape a name for easier identification.
                shape.Name = "DemoRectangle";

                // -----------------------------------------------------------------
                // 3. Retrieve the absolute X and Y coordinates of the shape.
                //    LeftToCorner  -> horizontal offset from worksheet left border (pixels)
                //    TopToCorner   -> vertical offset from worksheet top border (pixels)
                // -----------------------------------------------------------------
                int absoluteX = shape.LeftToCorner;
                int absoluteY = shape.TopToCorner;

                // -----------------------------------------------------------------
                // 4. Log the coordinates.
                // -----------------------------------------------------------------
                Console.WriteLine($"Shape \"{shape.Name}\" anchored at cell F5 has absolute position:");
                Console.WriteLine($"X (pixels from left border) : {absoluteX}");
                Console.WriteLine($"Y (pixels from top border)  : {absoluteY}");

                // -----------------------------------------------------------------
                // 5. Save the workbook (optional, just to verify the shape exists).
                // -----------------------------------------------------------------
                string outputPath = "ShapePositionDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}