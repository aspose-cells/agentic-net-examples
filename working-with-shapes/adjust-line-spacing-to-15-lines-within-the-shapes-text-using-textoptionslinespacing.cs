// Title: Set 1.5 line spacing for text inside an Excel shape with Aspose.Cells in C#
// Common Searches: Aspose.Cells C# set line spacing for shape text to 1.5 lines | How to change paragraph line spacing in an Excel rectangle shape using Aspose | C# example for adjusting line spacing of shape text in a workbook with Aspose.Cells | Set percentage line spacing for TextParagraphs in Aspose.Cells shape | Increase line spacing of shape text in Excel file using Aspose.Cells API
// Tags: shape text line spacing Aspose.Cells C# | TextParagraph line spacing percentage | adjust rectangle shape text formatting Aspose | Excel shape paragraph spacing C# | set line space size type Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace AdjustLineSpacingDemo
{
    // The sample creates a workbook, adds a rectangle shape containing multiline text, iterates through each TextParagraph in the shape's TextBody, sets LineSpaceSizeType to Percentage and LineSpace to 150 (representing 1.5 lines), optionally adjusts the font size via TextOptions.DoubleSize, and saves the file as an .xlsx workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add a rectangle shape that will contain text
                // Parameters: upper left row, upper left column, upper left offsetX, upper left offsetY, width, height
                Shape shape = sheet.Shapes.AddRectangle(2, 1, 0, 0, 300, 150);
                shape.Text = "First line of text\nSecond line of text\nThird line of text";

                // Adjust line spacing for each paragraph inside the shape
                TextParagraphCollection paragraphs = shape.TextBody.TextParagraphs;
                foreach (TextParagraph paragraph in paragraphs)
                {
                    // Use percentage unit (150% = 1.5 lines)
                    paragraph.LineSpaceSizeType = LineSpaceSizeType.Percentage;
                    paragraph.LineSpace = 150; // 150%
                }

                // Optional: set a font size so the effect is visible
                shape.TextOptions.DoubleSize = 12;

                // Save the workbook
                string outputPath = "ShapeLineSpacing_1_5Lines.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
