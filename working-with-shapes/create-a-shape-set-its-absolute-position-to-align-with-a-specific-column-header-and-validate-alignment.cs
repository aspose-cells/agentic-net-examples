using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeAlignmentDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Prepare a column header that we want to align the shape with
                //    Header will be placed in cell B1 (row 0, column 1)
                // -----------------------------------------------------------------
                const int headerRow = 0;      // Row index for the header (0‑based)
                const int headerColumn = 1;   // Column index for the header (0‑based)

                // Put some text into the header cell
                worksheet.Cells[headerRow, headerColumn].PutValue("Header Text");

                // Optionally set a known column width for column A (index 0) to make the
                // pixel calculation deterministic. Width is expressed in characters.
                worksheet.Cells.SetColumnWidth(0, 20); // Column A width = 20 characters

                // -----------------------------------------------------------------
                // 3. Calculate the expected pixel offset of the left edge of the header
                //    The left offset is the sum of the pixel widths of all columns
                //    that appear before the target column.
                // -----------------------------------------------------------------
                double expectedLeftPixels = 0;
                for (int col = 0; col < headerColumn; col++)
                {
                    // GetColumnWidthPixel returns the width of a column in pixels.
                    expectedLeftPixels += worksheet.Cells.GetColumnWidthPixel(col);
                }

                // The top offset is the sum of the pixel heights of rows before the header row.
                // Since the header is in the first row, the top offset is zero.
                double expectedTopPixels = 0;
                for (int row = 0; row < headerRow; row++)
                {
                    expectedTopPixels += worksheet.Cells.GetRowHeightPixel(row);
                }

                // -----------------------------------------------------------------
                // 4. Add a rectangle shape to the worksheet.
                //    AddRectangle(int topRow, int top, int leftColumn, int left, int height, int width)
                //    Offsets are in pixels.
                // -----------------------------------------------------------------
                Shape shape = worksheet.Shapes.AddRectangle(
                    topRow: 0,          // Upper‑left row index
                    top: 0,             // Vertical offset (pixels) from the row
                    leftColumn: 0,      // Upper‑left column index
                    left: 0,            // Horizontal offset (pixels) from the column
                    height: 30,         // Height in pixels
                    width: 100);        // Width in pixels

                // -----------------------------------------------------------------
                // 5. Position the shape so that its left edge aligns with the left edge
                //    of the header cell and its top edge aligns with the top of the header row.
                // -----------------------------------------------------------------
                shape.LeftToCorner = (int)Math.Round(expectedLeftPixels);
                shape.TopToCorner = (int)Math.Round(expectedTopPixels);

                // -----------------------------------------------------------------
                // 6. Validate the alignment.
                // -----------------------------------------------------------------
                bool leftMatches = shape.LeftToCorner == (int)Math.Round(expectedLeftPixels);
                bool topMatches = shape.TopToCorner == (int)Math.Round(expectedTopPixels);

                if (leftMatches && topMatches)
                {
                    Console.WriteLine("Shape successfully aligned with the column header.");
                    Console.WriteLine($"Expected LeftToCorner: {expectedLeftPixels} px, Actual: {shape.LeftToCorner} px");
                    Console.WriteLine($"Expected TopToCorner: {expectedTopPixels} px, Actual: {shape.TopToCorner} px");
                }
                else
                {
                    Console.WriteLine("Alignment validation failed.");
                    Console.WriteLine($"Expected LeftToCorner: {expectedLeftPixels} px, Actual: {shape.LeftToCorner} px");
                    Console.WriteLine($"Expected TopToCorner: {expectedTopPixels} px, Actual: {shape.TopToCorner} px");
                }

                // -----------------------------------------------------------------
                // 7. Save the workbook so you can visually inspect the result.
                // -----------------------------------------------------------------
                const string outputPath = "ShapeAlignmentDemo.xlsx";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while aligning the shape:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}