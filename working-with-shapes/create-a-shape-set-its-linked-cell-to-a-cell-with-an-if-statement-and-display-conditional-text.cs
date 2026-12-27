using System;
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

            // Put a sample value in A1 that the IF formula will evaluate
            sheet.Cells["A1"].PutValue(15); // Change this value to test different outcomes

            // Set an IF formula in B2: if A1 > 10 display "High", otherwise "Low"
            sheet.Cells["B2"].Formula = "=IF(A1>10,\"High\",\"Low\")";

            // Add a rectangle shape to the worksheet and obtain the Shape object directly
            // Parameters: shape type, upper-left row, upper-left column,
            // row offset (pixels), column offset (pixels), height (pixels), width (pixels)
            Shape shape = sheet.Shapes.AddShape(
                MsoDrawingType.Rectangle,
                5,          // upper-left row
                5,          // upper-left column
                0,          // row offset
                0,          // column offset
                30,         // height
                120);       // width

            // Link the shape to the cell containing the IF formula (B2)
            shape.LinkedCell = "B2";

            // Optional: set initial text (will be overridden by the linked cell's value at runtime)
            shape.Text = "Result will appear here";

            // Save the workbook to a file
            workbook.Save("ShapeLinkedCell.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}