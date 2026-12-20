// Title: Set FarEast and Latin fonts for multilingual text in a rectangle shape using Aspose.Cells for .NET (C#)
// Common Searches: how to assign MS Mincho to FarEast characters in an Aspose.Cells shape C# | Aspose.Cells C# set different fonts for Japanese and English text in a shape | changing LatinName and FarEastName properties of shape text in Excel with Aspose.Cells | multilingual font formatting for rectangle shape in Aspose.Cells .NET example | C# code to set FarEastName and LatinName for shape text in an XLSX workbook
// Tags: Aspose.Cells set FarEastName property C# | Aspose.Cells set LatinName property C# | multilingual font formatting shape Aspose.Cells | rectangle shape text font assignment Aspose.Cells | Excel shape text options FarEast Latin fonts .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace AsposeCellsMultilingualFontDemo
{
    // The example creates a new workbook, adds a rectangle shape containing mixed Latin and FarEast characters, and configures the shape's TextOptions so that the FarEast font is set to "MS Mincho" and the Latin font to "Arial" before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a rectangle shape that will contain multilingual text
                // Parameters: upper left row, upper left column, lower right row, lower right column, width (pixels), height (pixels)
                Shape shape = worksheet.Shapes.AddRectangle(2, 1, 5, 4, 300, 100);
                shape.Text = "Hello 世界!"; // Latin + FarEast characters

                // Access the first paragraph of the shape's text body
                TextParagraph paragraph = shape.TextBody.TextParagraphs[0];
                TextOptions textOptions = paragraph.TextOptions;

                // Set the FarEast (East Asian) font name and the Latin font name
                textOptions.FarEastName = "MS Mincho"; // FarEast font for Japanese/Chinese characters
                textOptions.LatinName = "Arial";       // Latin font for English characters

                // Optional: make the shape auto-size to its content
                // Note: In some Aspose.Cells versions Shape does not expose TextFrame; this line is omitted.
                // shape.TextFrame.AutoSize = true;

                // Save the workbook to a file
                string outputPath = "MultilingualFontDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"FarEast font set to: {textOptions.FarEastName}");
                Console.WriteLine($"Latin font set to: {textOptions.LatinName}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
