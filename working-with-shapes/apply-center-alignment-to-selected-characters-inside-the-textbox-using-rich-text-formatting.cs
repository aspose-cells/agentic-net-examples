using System;
using System.Drawing;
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
            int textBoxIndex = worksheet.TextBoxes.Add(2, 2, 300, 100);
            TextBox textBox = worksheet.TextBoxes[textBoxIndex];

            // Set the full text of the textbox
            textBox.Text = "Aspose.Cells Rich Text Alignment Example";

            // Center align the entire text (per‑character alignment is not supported)
            textBox.TextHorizontalAlignment = TextAlignmentType.Center;

            // Apply rich formatting to the word "Rich"
            // Characters method uses zero‑based index. "Aspose.Cells " = 13 characters,
            // so "Rich" starts at index 13 and has length 4.
            textBox.Characters(13, 4).Font.IsBold = true;
            textBox.Characters(13, 4).Font.Color = Color.Blue;

            // Save the workbook to a file
            string outputPath = "CenterAlignedCharactersInTextBox.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}