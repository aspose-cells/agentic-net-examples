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

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Set a numeric value in cell A1
            Cell cell = sheet.Cells["A1"];
            cell.PutValue(1234567);

            // Apply number format with thousand separator
            Style style = cell.GetStyle();
            style.Custom = "#,##0";
            cell.SetStyle(style);

            // Add a rectangle shape
            // Parameters: drawing type, upper left row, upper left column, top, left, height, width
            Shape shape = sheet.Shapes.AddShape(MsoDrawingType.Rectangle, 2, 2, 0, 0, 100, 30);

            // Display the formatted value of cell A1 inside the shape
            shape.Text = cell.StringValue; // uses the cell's formatted string (e.g., "1,234,567")

            // Center the text inside the shape
            shape.TextHorizontalAlignment = TextAlignmentType.Center;
            shape.TextVerticalAlignment = TextAlignmentType.Center;

            // Save the workbook
            workbook.Save("ShapeLinkedToCell.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}