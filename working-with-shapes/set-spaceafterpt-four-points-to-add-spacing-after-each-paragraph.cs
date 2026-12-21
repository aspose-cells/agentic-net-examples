// Title: How to set a 4‑point SpaceAfter value for each paragraph in a text box shape using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set 4 point space after each paragraph in a text box | How to adjust paragraph spacing after in Excel shape with Aspose.Cells .NET | Aspose.Cells TextParagraph SpaceAfterSizeType Points example code | Add line spacing after paragraphs in a worksheet text box using Aspose.Cells | Persist paragraph SpaceAfter setting in saved Excel file with Aspose.Cells
// Tags: Aspose.Cells set paragraph SpaceAfter points | text box shape paragraph spacing .NET | Excel shape TextParagraph line spacing | C# configure SpaceAfterSizeType Points | Aspose.Cells paragraph spacing persistence

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

// The C# sample creates a workbook, adds a text box with multiple paragraphs, sets each TextParagraph's SpaceAfterSizeType to Points and SpaceAfter to 4, saves the file, reloads it, and prints the persisted spacing values to verify the configuration.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a text box shape to the worksheet
            // Parameters: upper left row, upper left column, upper left offset X, upper left offset Y, width, height
            Shape textBox = worksheet.Shapes.AddTextBox(0, 0, 0, 0, 400, 200);

            // Set the text with multiple paragraphs (line breaks create new paragraphs)
            textBox.Text = "First paragraph\nSecond paragraph\nThird paragraph";

            // Retrieve the collection of paragraphs inside the text box
            TextParagraphCollection paragraphs = textBox.TextBody.TextParagraphs;

            // Apply a spacing of 4 points after each paragraph
            foreach (TextParagraph paragraph in paragraphs)
            {
                // Ensure the size type is set to points
                paragraph.SpaceAfterSizeType = LineSpaceSizeType.Points;

                // Set the actual space after value (4 points)
                paragraph.SpaceAfter = 4;
            }

            // Define output file path
            string outputPath = "SpaceAfterDemo.xlsx";

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");

            // Reload the workbook to verify that the settings persisted
            Workbook loadedWorkbook = new Workbook(outputPath);
            Shape loadedShape = loadedWorkbook.Worksheets[0].Shapes[0];
            TextParagraphCollection loadedParagraphs = loadedShape.TextBody.TextParagraphs;

            Console.WriteLine("Verification of SpaceAfter values after reload:");
            for (int i = 0; i < loadedParagraphs.Count; i++)
            {
                TextParagraph p = loadedParagraphs[i];
                Console.WriteLine($"Paragraph {i + 1}: SpaceAfter = {p.SpaceAfter} points, SizeType = {p.SpaceAfterSizeType}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
