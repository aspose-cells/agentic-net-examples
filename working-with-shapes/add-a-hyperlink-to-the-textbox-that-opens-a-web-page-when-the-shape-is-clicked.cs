using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsHyperlinkExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add a TextBox shape to the worksheet
                // Parameters: upper left row, upper left column, top offset, left offset, height, width (all in pixels)
                Shape textBox = sheet.Shapes.AddTextBox(
                    2,   // Upper left row (row 3 in Excel, zero‑based)
                    2,   // Upper left column (column C, zero‑based)
                    0,   // Top offset (pixels)
                    0,   // Left offset (pixels)
                    100, // Height (pixels)
                    200  // Width (pixels)
                );

                // Set the displayed text of the textbox
                textBox.Text = "Click here to open Aspose website";

                // Configure the hyperlink of the shape (the Hyperlink property is read‑only but its members are settable)
                Hyperlink hyperlink = textBox.Hyperlink;
                hyperlink.Address = "https://www.aspose.com";
                hyperlink.ScreenTip = "Go to Aspose website";

                // Save the workbook to a file
                string outputPath = "TextBoxWithHyperlink.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file in Excel and click the textbox to verify the hyperlink.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}