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

            // Add a textbox shape.
            // Parameters: upperRow, leftColumn, upperRowOffset, leftColumnOffset, width, height
            Shape textBox = worksheet.Shapes.AddTextBox(2, 0, 0, 0, 300, 100);

            // Set a long text that should wrap inside the textbox
            textBox.Text = "This is a very long sentence that should automatically wrap inside the textbox shape when the text exceeds the shape's width. " +
                           "Aspose.Cells provides the IsTextWrapped property to control this behavior.";

            // Enable text wrapping for the shape
            textBox.IsTextWrapped = true;

            // Optionally, adjust the shape's autofit behavior (not required for wrapping but useful for visibility)
            // Here we simply ensure the row height is enough to display wrapped text
            worksheet.AutoFitRow(2);
            worksheet.AutoFitRow(3);
            worksheet.AutoFitRow(4);

            // Save the workbook
            string outputPath = "TextboxWrapDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'. Text wrapping is enabled in the textbox.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}