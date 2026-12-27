// Title: How to place a rectangle shape at a specific cell using column‑width and row‑height pixel offsets in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set rectangle shape position using UpperDeltaX UpperDeltaY | calculate pixel offset of column A and row 1 for shape placement in Aspose.Cells | add shape anchored to B2 cell with exact pixel alignment Aspose.Cells .NET | determine absolute position of a shape based on column width and row height in Aspose.Cells | validate shape offsets after applying UpperDeltaX UpperDeltaY in Aspose.Cells
// Tags: rectangle shape positioning with UpperDeltaX UpperDeltaY Aspose.Cells | pixel offset calculation from column width Aspose.Cells | pixel offset calculation from row height Aspose.Cells | add rectangle shape anchored to specific cell Aspose.Cells | shape alignment validation Aspose.Cells .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a workbook, sets custom column widths and row heights, computes the pixel offsets of the preceding column and row, adds a rectangle shape anchored to cell B2, applies the calculated offsets via UpperDeltaX and UpperDeltaY, verifies the alignment, and saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Define column widths (in characters) and row heights (in points)
            // ------------------------------------------------------------
            // Set column widths for columns A (0), B (1), C (2)
            sheet.Cells.SetColumnWidth(0, 15); // Column A
            sheet.Cells.SetColumnWidth(1, 20); // Column B
            sheet.Cells.SetColumnWidth(2, 10); // Column C

            // Set row heights for rows 1 (0), 2 (1), 3 (2)
            sheet.Cells.SetRowHeight(0, 30); // Row 1
            sheet.Cells.SetRowHeight(1, 40); // Row 2
            sheet.Cells.SetRowHeight(2, 25); // Row 3

            // ------------------------------------------------------------
            // 2. Choose a target cell where the shape's top‑left corner should start
            //    (e.g., cell B2 -> row index 1, column index 1)
            // ------------------------------------------------------------
            int targetRow = 1;      // B2 row (zero‑based)
            int targetColumn = 1;   // B2 column (zero‑based)

            // ------------------------------------------------------------
            // 3. Calculate the absolute pixel offset of the target cell
            //    Aspose.Cells provides helper methods to get pixel dimensions.
            // ------------------------------------------------------------
            // Pixel offset from the left edge of column A to the left edge of column B
            double leftOffsetPixels = sheet.Cells.GetColumnWidthPixel(0); // width of column A

            // Pixel offset from the top edge of row 1 to the top edge of row 2
            double topOffsetPixels = sheet.Cells.GetRowHeightPixel(0); // height of row 1

            // ------------------------------------------------------------
            // 4. Add a rectangle shape anchored to the target cell.
            //    Offsets are in pixels.
            // ------------------------------------------------------------
            int shapeWidth = 150;   // desired width in pixels
            int shapeHeight = 80;   // desired height in pixels

            // AddRectangle now returns a RectangleShape object (newer API)
            RectangleShape shape = sheet.Shapes.AddRectangle(
                targetRow,          // upper left row index
                targetColumn,       // upper left column index
                0,                  // upper left row offset (pixels)
                0,                  // upper left column offset (pixels)
                shapeWidth,
                shapeHeight);

            // ------------------------------------------------------------
            // 5. Apply the calculated absolute offsets using UpperDeltaX/Y.
            // ------------------------------------------------------------
            shape.UpperDeltaX = (int)Math.Round(leftOffsetPixels);
            shape.UpperDeltaY = (int)Math.Round(topOffsetPixels);

            // ------------------------------------------------------------
            // 6. Validation – ensure the shape's offsets match the expected values.
            // ------------------------------------------------------------
            bool isXAligned = shape.UpperDeltaX == (int)Math.Round(leftOffsetPixels);
            bool isYAligned = shape.UpperDeltaY == (int)Math.Round(topOffsetPixels);

            Console.WriteLine("Expected Left Offset (px):  " + leftOffsetPixels);
            Console.WriteLine("Actual   UpperDeltaX (px): " + shape.UpperDeltaX);
            Console.WriteLine("X Alignment Correct: " + isXAligned);
            Console.WriteLine();
            Console.WriteLine("Expected Top Offset (px):   " + topOffsetPixels);
            Console.WriteLine("Actual   UpperDeltaY (px): " + shape.UpperDeltaY);
            Console.WriteLine("Y Alignment Correct: " + isYAligned);

            // ------------------------------------------------------------
            // 7. Save the workbook to verify the shape placement visually.
            // ------------------------------------------------------------
            string outputPath = "ShapeAbsolutePositionDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("\nWorkbook saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
