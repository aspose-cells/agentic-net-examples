// Title: How to set a paragraph's line spacing to 12 points in a text box shape with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set paragraph line spacing to 12 points in a textbox | Change line spacing of text box paragraphs in Excel using Aspose.Cells .NET | Set LineSpaceSizeType to Points for a TextParagraph in Aspose.Cells | C# example for adjusting line spacing of shape text in an Excel workbook | Define 12‑point line spacing for a textbox shape with Aspose.Cells API
// Tags: Aspose.Cells TextParagraph line spacing configuration | C# set textbox paragraph spacing in Excel | LineSpaceSizeType Points usage Aspose.Cells | Excel shape text formatting with Aspose.Cells | twelve point paragraph spacing .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

// The sample creates a workbook, adds a textbox shape, inserts two paragraphs, selects a TextParagraph, sets its LineSpaceSizeType to Points and LineSpace to 12, and saves the file as an .xlsx workbook.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // Add a text box shape to the worksheet
        // Parameters: upper left row, upper left column, offsetX, offsetY, width, height
        Shape textBox = sheet.Shapes.AddTextBox(2, 2, 0, 0, 300, 200);

        // Provide multiline text to create separate paragraphs
        textBox.Text = "First paragraph\nSecond paragraph";

        // Access the collection of text paragraphs within the text box
        TextParagraphCollection paragraphs = textBox.TextBody.TextParagraphs;

        // Choose a paragraph to modify (second paragraph if it exists, otherwise the first)
        TextParagraph paragraphToModify;
        if (paragraphs.Count > 1)
        {
            paragraphToModify = paragraphs[1];
        }
        else
        {
            paragraphToModify = paragraphs[0];
        }

        // Set line spacing type to points and define the spacing as twelve points
        paragraphToModify.LineSpaceSizeType = LineSpaceSizeType.Points;
        paragraphToModify.LineSpace = 12; // 12 points line spacing

        // Save the workbook to a file
        string outputPath = "LineSpacingDemo.xlsx";
        workbook.Save(outputPath);

        Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
    }
}
