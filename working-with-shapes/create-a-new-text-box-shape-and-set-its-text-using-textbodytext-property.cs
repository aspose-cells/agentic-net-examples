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

            // Add a TextBox shape to the worksheet
            // Parameters: upper left row, upper left column, row offset (pixels), column offset (pixels), width (pixels), height (pixels)
            Shape textBox = sheet.Shapes.AddTextBox(2, 2, 0, 0, 200, 100);

            // Set the text of the TextBox
            textBox.TextBody.Text = "This is a sample text inside the textbox.";

            // Save the workbook to a file
            string outputPath = "TextBoxExample.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}