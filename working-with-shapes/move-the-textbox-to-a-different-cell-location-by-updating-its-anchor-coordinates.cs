using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Path to the output workbook
            string outputPath = "MovedTextboxDemo.xlsx";

            // Create a new workbook
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // -----------------------------------------------------------------
            // Step 1: Add a TextBox shape at an initial location (cell A1)
            // -----------------------------------------------------------------
            int startRow = 0;      // A1 -> row 0
            int startColumn = 0;   // A1 -> column 0
            int topOffset = 0;
            int leftOffset = 0;
            int width = 150;
            int height = 50;

            Shape textBox = sheet.Shapes.AddTextBox(startRow, startColumn, topOffset, leftOffset, width, height);
            textBox.Text = "Original TextBox";
            textBox.Placement = PlacementType.FreeFloating; // keep it free‑floating

            Console.WriteLine($"Textbox created at cell A1 (Row={startRow}, Column={startColumn}).");

            // ---------------------------------------------------------------
            // Step 2: Move the TextBox to a different cell (C5) by updating its anchor
            // ---------------------------------------------------------------
            int targetRow = 4;      // Row 5 in Excel (C5)
            int targetColumn = 2;   // Column C

            // Update the anchor coordinates (upper‑left and lower‑right corners)
            textBox.UpperLeftRow = targetRow;
            textBox.UpperLeftColumn = targetColumn;

            // Keep the same size by extending the lower‑right corner a few rows/columns
            textBox.LowerRightRow = targetRow + 2;
            textBox.LowerRightColumn = targetColumn + 3;

            Console.WriteLine($"Textbox anchor updated: UpperLeft({targetRow},{targetColumn}) " +
                              $"LowerRight({textBox.LowerRightRow},{textBox.LowerRightColumn}).");

            // ---------------------------------------------------------------
            // Step 3: Save the workbook
            // ---------------------------------------------------------------
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}