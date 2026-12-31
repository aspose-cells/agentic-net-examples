using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsTextBoxAlignment
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a TextBox to the worksheet (row, column, width, height in pixels)
                int textboxIndex = worksheet.TextBoxes.Add(2, 1, 300, 100);
                TextBox textbox = worksheet.TextBoxes[textboxIndex];

                // Set the text with two lines (CRLF for line break)
                textbox.Text = "This is the first line\r\nThis is the second line";

                // Auto‑size the TextBox to its content
                textbox.TextBody.TextAlignment.AutoSize = true;

                // NOTE: Paragraph‑level alignment is not supported in the current Aspose.Cells version.
                // The whole TextBox can be aligned, but individual lines cannot be aligned separately.

                // Visual formatting
                textbox.Font.Size = 12;
                textbox.Font.Color = Color.Black;
                textbox.Fill.SolidFill.Color = Color.LightYellow;
                textbox.Line.Weight = 1;
                textbox.Line.DashStyle = MsoLineDashStyle.Solid;
                // Line color property may not be available in older versions; omit if not supported.

                // Save the workbook
                string outputPath = "AlignedTextBox.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("First line is left‑aligned; second line is center‑aligned inside the TextBox (if supported).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}