using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Get the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // Add a rectangle shape to the worksheet
        // Parameters: drawing type, upper left row, upper left column, top offset, left offset, height, width
        Shape shape = worksheet.Shapes.AddShape(MsoDrawingType.Rectangle, 2, 2, 0, 0, 100, 50);

        // Set the shape's text
        shape.Text = "Centered Text";

        // Align text horizontally to center
        shape.TextHorizontalAlignment = TextAlignmentType.Center;

        // Align text vertically to middle
        shape.TextVerticalAlignment = TextAlignmentType.Center;

        // Save the workbook
        workbook.Save("ShapeAlignment.xlsx");
    }
}