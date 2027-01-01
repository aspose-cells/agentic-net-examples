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

            // Put a value into a cell that will be used for replacement
            const string cellAddress = "A1";
            const string replacementText = "Replaced Text";
            sheet.Cells[cellAddress].PutValue(replacementText);

            // Add a textbox shape to the worksheet
            // Parameters: upper left row, top offset, upper left column, left offset, height, width
            int upperLeftRow = 2;
            int topOffset = 0;
            int upperLeftColumn = 2;
            int leftOffset = 0;
            int height = 60;
            int width = 200;

            Shape textBox = sheet.Shapes.AddTextBox(upperLeftRow, topOffset, upperLeftColumn, leftOffset, height, width);
            // Set initial placeholder text inside the shape
            const string placeholder = "PLACEHOLDER";
            textBox.Text = placeholder;

            // Verify initial state
            Console.WriteLine($"Initial shape text: \"{textBox.Text}\"");

            // Use Worksheet.Replace to replace the placeholder with the cell's value
            // This method also updates text inside shapes (textbox, comment, header/footer, etc.)
            int replacedCount = sheet.Replace(placeholder, replacementText);
            Console.WriteLine($"Worksheet.Replace performed {replacedCount} replacement(s).");

            // After replacement, read the shape's text to verify it was updated
            string updatedShapeText = textBox.Text;
            Console.WriteLine($"Updated shape text: \"{updatedShapeText}\"");

            // Simple verification logic
            if (updatedShapeText == replacementText)
            {
                Console.WriteLine("Verification succeeded: shape text matches the replaced cell value.");
            }
            else
            {
                Console.WriteLine("Verification failed: shape text does not match the expected value.");
            }

            // Save the workbook to inspect the result manually if needed
            string outputPath = "ShapeReplaceDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}