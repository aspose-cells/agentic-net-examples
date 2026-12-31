using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkToCellDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate some data
                cells["A1"].PutValue(10);
                cells["B1"].PutValue(20);

                // Set a nested formula in C1: =A1 + (B1 * 2)
                cells["C1"].Formula = "=A1 + (B1 * 2)";

                // Calculate all formulas so that the result is available
                workbook.CalculateFormula();

                // Retrieve the calculated result for verification
                string calculatedResult = cells["C1"].StringValue;
                Console.WriteLine($"Calculated result in C1: {calculatedResult}");

                // Add a TextBox shape to the worksheet (near D2)
                int upperLeftRow = 1;   // Row 2 (0‑based)
                int top = 0;
                int upperLeftColumn = 3; // Column D (0‑based)
                int left = 0;
                int height = 50; // pixels
                int width = 150; // pixels

                Shape textBox = worksheet.Shapes.AddTextBox(upperLeftRow, top, upperLeftColumn, left, height, width);
                textBox.Text = "Placeholder"; // Initial text (will be overwritten by link)

                // Link the shape to cell C1 by setting its text to a formula reference
                textBox.Text = "=C1";

                // After linking, the shape's text should automatically reflect the cell's value.
                // Verify this by reading the shape's text.
                string shapeText = textBox.Text;
                Console.WriteLine($"Shape text after linking: {shapeText}");

                // Simple verification
                if (shapeText == calculatedResult)
                {
                    Console.WriteLine("Verification succeeded: Shape reflects the final formula result.");
                }
                else
                {
                    Console.WriteLine("Verification failed: Shape text does not match the cell result.");
                }

                // Save the workbook to a file
                string outputPath = "ShapeLinkedToCell.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}