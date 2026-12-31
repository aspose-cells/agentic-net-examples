using System;
using System.IO;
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

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Put some sample text so the cells are visible
            sheet.Cells["B2"].PutValue("Start");
            sheet.Cells["E2"].PutValue("End");

            // -----------------------------------------------------------------
            // Add a horizontal line shape that will be resized to span B2:E2
            // -----------------------------------------------------------------
            // Row and column indices are zero‑based. B2/E2 correspond to row 1,
            // column 1 (B) and column 4 (E) respectively.
            int topRow = 1;          // row index for B2/E2
            int leftColumn = 1;      // column index for B (start of the line)
            int topOffset = 0;       // pixel offset from the top of the row
            int leftOffset = 0;      // pixel offset from the left of the column

            // Initial size – height = 0 for a horizontal line, width is a placeholder.
            int height = 0;
            int widthPlaceholder = 400; // will be corrected later

            // Add the line shape
            LineShape line = sheet.Shapes.AddLine(topRow, topOffset, leftColumn, leftOffset, height, widthPlaceholder);

            // Set line thickness (weight) and color
            line.Line.Weight = 2; // thickness in points
            line.Line.SolidFill.Color = System.Drawing.Color.Red; // correct way to set line color

            // Make the line move and size with the cells it is anchored to
            line.Placement = PlacementType.MoveAndSize;

            // ---------------------------------------------------------------
            // Adjust the line width so it exactly covers columns B through E
            // ---------------------------------------------------------------
            int startCol = 1; // B
            int endCol = 4;   // E
            double totalPixelWidth = 0;
            for (int col = startCol; col <= endCol; col++)
            {
                totalPixelWidth += sheet.Cells.GetColumnWidthPixel(col);
            }

            // Set the shape's width to the calculated pixel width
            line.Width = (int)totalPixelWidth;

            // Save the workbook
            const string outputFile = "LineResizeDemo.xlsx";
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}