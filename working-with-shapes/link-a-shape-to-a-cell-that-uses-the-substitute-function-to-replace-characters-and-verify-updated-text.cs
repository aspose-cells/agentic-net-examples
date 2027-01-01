using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class ShapeLinkExample
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Set original text in cell A1
            Cell cellA1 = sheet.Cells["A1"];
            cellA1.PutValue("Hello World");

            // Set formula in cell B1 using SUBSTITUTE to replace "World" with "Aspose"
            Cell cellB1 = sheet.Cells["B1"];
            cellB1.Formula = "=SUBSTITUTE(A1,\"World\",\"Aspose\")";

            // Add a textbox shape to the worksheet
            // Parameters: upper left row, upper left column, lower right row, lower right column, width, height
            TextBox shape = sheet.Shapes.AddTextBox(2, 0, 2, 0, 200, 50);

            // Link the shape's text to cell B1 using a formula reference
            shape.Text = "={B1}";

            // Recalculate the workbook to evaluate formulas
            workbook.CalculateFormula();

            // Verify that the shape's text reflects the substituted value
            Console.WriteLine("Shape text after initial calculation: " + shape.Text);

            // Change the source cell value to see if the shape updates
            cellA1.PutValue("Goodbye World");
            workbook.CalculateFormula();

            // Verify updated shape text
            Console.WriteLine("Shape text after updating A1: " + shape.Text);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}