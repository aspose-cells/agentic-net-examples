using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Create a new workbook.
        Workbook workbook = new Workbook();

        // Get the first worksheet.
        Worksheet sheet = workbook.Worksheets[0];

        // Put source text in cell A1.
        sheet.Cells["A1"].PutValue("HelloWorld");

        // In cell B1 set a formula that extracts a substring using MID.
        // This will extract 5 characters starting from the 2nd character ("elloW").
        sheet.Cells["B1"].Formula = "=MID(A1,2,5)";

        // Add a rectangle shape to the worksheet.
        // Parameters: type, upper left row, upper left column, top, left, height, width
        Shape shape = sheet.Shapes.AddShape(
            MsoDrawingType.Rectangle, // shape type
            2,    // upper left row (zero‑based)
            2,    // upper left column (zero‑based)
            0,    // top offset in pixels
            0,    // left offset in pixels
            60,   // height in points
            200); // width in points

        // Set some initial text for the shape.
        shape.Text = "Extracted substring: ";

        // Link the shape to cell B1 so it displays the result of the MID formula.
        shape.LinkedCell = "B1";

        // Save the workbook to a file.
        workbook.Save("ShapeLinkedCell.xlsx");
    }
}