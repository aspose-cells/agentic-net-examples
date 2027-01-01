using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet sheet = workbook.Worksheets[0];

        // Set a cell formula that uses REPT to repeat characters, e.g., repeat "★" 5 times
        Cell targetCell = sheet.Cells["A1"];
        targetCell.Formula = @"=REPT(""★"",5)";

        // Add a rectangle shape to the worksheet
        // Parameters: shape type, upper left row, upper left column, upper left offset (pixels), height (pixels), width (pixels)
        Shape shape = sheet.Shapes.AddShape(MsoDrawingType.Rectangle, 2, 1, 0, 0, 100, 30);

        // Link the shape's displayed text to the cell containing the REPT formula
        // By setting the shape's text to a formula reference, the shape will show the cell's evaluated value
        shape.Text = "=A1";

        // Optional: format the shape (e.g., center the text)
        shape.TextHorizontalAlignment = TextAlignmentType.Center;
        shape.TextVerticalAlignment = TextAlignmentType.Center;

        // Save the workbook to a file
        workbook.Save("LinkedShapeWithRept.xlsx");
    }
}