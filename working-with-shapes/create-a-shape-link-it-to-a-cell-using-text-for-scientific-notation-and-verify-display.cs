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
            Worksheet sheet = workbook.Worksheets[0];

            // Put a numeric value into cell A1
            Cell targetCell = sheet.Cells["A1"];
            targetCell.PutValue(123456789);

            // Add a textbox shape to the worksheet
            // Parameters: upper left row, upper left column, row offset (pixels), column offset (pixels), width, height
            Shape shape = sheet.Shapes.AddTextBox(2, 0, 0, 0, 150, 30);

            // Link the shape's text to the cell using TEXT function for scientific notation
            shape.Text = "=TEXT(A1,\"0.00E+00\")";

            // Ensure the shape is not locked and can be freely positioned
            shape.IsLocked = false;
            shape.Placement = PlacementType.FreeFloating;

            // Recalculate formulas so the shape displays the evaluated result
            workbook.CalculateFormula();

            // Retrieve the displayed text of the shape
            string displayedText = shape.Text;
            Console.WriteLine("Shape displays: " + displayedText);

            // Expected scientific notation for 123456789 with format "0.00E+00" is "1.23E+08"
            if (displayedText == "1.23E+08")
            {
                Console.WriteLine("Verification succeeded: scientific notation displayed correctly.");
            }
            else
            {
                Console.WriteLine("Verification failed: unexpected display.");
            }

            // Save the workbook to a file
            string outputPath = "ShapeLinkedToCell.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}