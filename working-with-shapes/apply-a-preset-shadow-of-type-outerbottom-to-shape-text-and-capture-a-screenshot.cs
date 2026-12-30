using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Drawing.Texts;

namespace ApplyShadowAndCapture
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Add a TextBox shape that will contain the text.
                // -----------------------------------------------------------------
                // Parameters: upper left row, upper left column, upper left offset X,
                // upper left offset Y, width (pixels), height (pixels)
                int textboxIndex = sheet.TextBoxes.Add(2, 1, 150, 100);
                TextBox textBox = sheet.TextBoxes[textboxIndex];

                // Set the displayed text.
                textBox.Text = "Aspose.Cells - OuterBottom Shadow";

                // Format the text.
                textBox.Font.IsBold = true;
                textBox.Font.Size = 14;
                textBox.Font.Color = Color.DarkBlue;

                // -----------------------------------------------------------------
                // 3. Apply the preset shadow of type OuterBottom to the shape.
                // -----------------------------------------------------------------
                textBox.ShadowEffect.PresetType = PresetShadowType.OffsetBottom;
                textBox.ShadowEffect.Transparency = 0.3; // 30% transparent
                textBox.ShadowEffect.Size = 100;        // 100% size (default)
                textBox.ShadowEffect.Distance = 5;      // distance from the shape

                // -----------------------------------------------------------------
                // 4. Save the workbook (optional, to verify the result in Excel).
                // -----------------------------------------------------------------
                string excelPath = "ShadowDemo.xlsx";
                workbook.Save(excelPath);
                Console.WriteLine($"Workbook saved to '{excelPath}'.");

                // -----------------------------------------------------------------
                // 5. Capture a screenshot of the whole worksheet.
                // -----------------------------------------------------------------
                string sheetImagePath = "WorksheetScreenshot.png";
                // Save the first worksheet as an image.
                workbook.Save(sheetImagePath, SaveFormat.Png);
                Console.WriteLine($"Worksheet screenshot saved to '{sheetImagePath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}