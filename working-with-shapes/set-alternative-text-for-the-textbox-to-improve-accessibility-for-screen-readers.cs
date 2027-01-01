// Title: How to add alternative (accessible) text to a TextBox shape in an Excel file using Aspose.Cells for .NET
// Common Searches: Aspose.Cells set AlternativeText for TextBox in C# | add accessibility description to Excel textbox with Aspose.Cells .NET | C# code to make Excel shape readable by screen readers using Aspose.Cells | Aspose.Cells TextBox placement MoveAndSize example | save workbook with accessible textbox using Aspose.Cells | how to create a textbox with alt text in an XLSX using Aspose.Cells
// Tags: Aspose.Cells TextBox AlternativeText | Excel shape accessibility C# | Aspose.Cells MoveAndSize placement | create textbox worksheet Aspose.Cells | screen reader friendly Excel shapes

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a new workbook, inserts a TextBox on the first worksheet, sets its visible text, assigns AlternativeText for screen‑reader accessibility, configures the shape to move and size with cells, and saves the file as TextboxWithAltText.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a textbox to the worksheet
            // Parameters: topRow, leftColumn, height (pixels), width (pixels)
            int textBoxIndex = worksheet.TextBoxes.Add(1, 1, 100, 200);
            TextBox textBox = worksheet.TextBoxes[textBoxIndex];

            // Set the visible text of the textbox
            textBox.Text = "Important note for users.";

            // Set alternative (accessible) text for screen readers
            textBox.AlternativeText = "This textbox contains an important note about the data displayed in the sheet.";

            // Optional: make the textbox move and size with cells
            textBox.Placement = PlacementType.MoveAndSize;

            // Save the workbook
            string outputPath = "TextboxWithAltText.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
