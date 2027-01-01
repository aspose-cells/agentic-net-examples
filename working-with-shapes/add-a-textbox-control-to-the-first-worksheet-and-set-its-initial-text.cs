// Title: Add a formatted TextBox with initial text to the first worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to add a textbox shape to a worksheet with Aspose.Cells in C# | setting initial text and font properties for an Aspose.Cells TextBox | Aspose.Cells free‑floating textbox placement example C# | specify textbox size and position on a worksheet using Aspose.Cells
// Tags: add textbox shape Aspose.Cells | set textbox text Aspose.Cells | format textbox font Aspose.Cells | configure free floating placement Aspose.Cells | save workbook with textbox Aspose.Cells XLSX

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

// Creates a new workbook, adds a TextBox to the first worksheet, sets its initial text, applies font styling, configures free‑floating placement, and saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook.
            Workbook workbook = new Workbook();

            // Get the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a TextBox to the worksheet.
            // Parameters: upper left row, upper left column, width (pixels), height (pixels)
            int textBoxIndex = worksheet.TextBoxes.Add(2, 1, 200, 100);
            TextBox textBox = worksheet.TextBoxes[textBoxIndex];

            // Set the initial text of the TextBox.
            textBox.Text = "Hello, Aspose.Cells TextBox!";

            // Optional: format the text.
            textBox.Font.Name = "Arial";
            textBox.Font.Size = 12;
            textBox.Font.IsBold = true;
            textBox.Font.Color = Color.Blue;

            // Optional: set placement type (free floating means it does not move/size with cells).
            textBox.Placement = PlacementType.FreeFloating;

            // Save the workbook.
            string outputFile = "TextBoxDemo.xlsx";
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
