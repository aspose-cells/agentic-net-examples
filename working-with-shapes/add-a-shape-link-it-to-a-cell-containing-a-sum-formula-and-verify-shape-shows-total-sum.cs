using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data in column A
            worksheet.Cells["A1"].PutValue(10);
            worksheet.Cells["A2"].PutValue(20);
            worksheet.Cells["A3"].PutValue(30);

            // Insert a SUM formula in cell A4
            worksheet.Cells["A4"].Formula = "=SUM(A1:A3)";

            // Calculate all formulas so the result is available
            workbook.CalculateFormula();

            // Add a rectangle shape to the worksheet
            // Parameters: drawing type, upper left row, upper left column, top, left, height, width
            Shape shape = worksheet.Shapes.AddShape(MsoDrawingType.Rectangle, 5, 0, 5, 0, 100, 30);

            // Set the shape's text to the value of cell A4 (simulating a link)
            shape.Text = worksheet.Cells["A4"].StringValue;

            // Verify that the shape shows the total sum
            Console.WriteLine("Cell A4 value (calculated): " + worksheet.Cells["A4"].StringValue);
            Console.WriteLine("Shape displayed text: " + shape.Text);

            // Save the workbook (optional, for visual inspection)
            workbook.Save("ShapeLinkedToSum.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}