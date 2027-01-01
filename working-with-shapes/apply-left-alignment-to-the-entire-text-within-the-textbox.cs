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

            // Add a textbox to the worksheet (row, column, width, height in pixels)
            int textboxIndex = worksheet.TextBoxes.Add(2, 2, 300, 100);
            TextBox textBox = worksheet.TextBoxes[textboxIndex];

            // Set the text content of the textbox
            textBox.Text = "This is a sample text inside the textbox. All lines will be left‑aligned.";

            // Apply left alignment to the entire text using the Shape's TextHorizontalAlignment property
            textBox.TextHorizontalAlignment = TextAlignmentType.Left;

            // Save the workbook to a file
            string outputPath = "LeftAlignedTextBox.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}