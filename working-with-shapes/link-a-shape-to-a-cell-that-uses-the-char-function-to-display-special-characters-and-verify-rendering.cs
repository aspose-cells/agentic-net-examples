using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class ShapeLinkExample
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Set a formula in cell A1 that uses UNICHAR to display a special character (e.g., snowman)
            Cell targetCell = sheet.Cells["A1"];
            targetCell.Formula = "=UNICHAR(9731)";

            // Calculate formulas so the cell contains the actual character value
            workbook.CalculateFormula();

            // Add a textbox shape to the worksheet
            // Parameters: upper left row, upper left column, top, left, width, height (in points)
            Shape shape = sheet.Shapes.AddTextBox(2, 0, 2, 0, 200, 50);

            // Link the shape's text to the value of the target cell
            shape.Text = targetCell.StringValue;

            // Verify that the shape displays the same character as the cell
            if (shape.Text == targetCell.StringValue)
            {
                Console.WriteLine("Shape successfully linked to cell. Rendered character: " + shape.Text);
            }
            else
            {
                Console.WriteLine("Linking failed. Shape text: " + shape.Text + " Cell value: " + targetCell.StringValue);
            }

            // Save the workbook to a file
            workbook.Save("ShapeLinkedToCharCell.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}